"""Minimal OAuth password gate for remote MCP access."""

from __future__ import annotations

import base64
import hashlib
import hmac
import html
import json
import os
import secrets
import time
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any
from urllib.parse import urlencode

from starlette.applications import Starlette
from starlette.datastructures import FormData
from starlette.requests import Request
from starlette.responses import HTMLResponse, JSONResponse, RedirectResponse, Response
from starlette.routing import Route

ACCESS_TOKEN_TTL_SECONDS = 24 * 60 * 60
CODE_TTL_SECONDS = 5 * 60


@dataclass
class OAuthCode:
    token: str
    expires: float


@dataclass
class OAuthClient:
    redirect_uris: list[str]
    client_name: str | None
    issued_at: int


codes: dict[str, OAuthCode] = {}
clients: dict[str, OAuthClient] = {}


def auth_enabled() -> bool:
    return bool(os.environ.get("MCP_AUTH_PASSWORD", ""))


def service_name() -> str:
    return os.environ.get("MCP_AUTH_SERVICE_NAME", "microsoft-todo-mcp-server")


def public_base_url() -> str:
    return os.environ.get("PUBLIC_BASE_URL", "").rstrip("/")


def oauth_base_path() -> str:
    return os.environ.get("MCP_OAUTH_BASE_PATH", "/mcp/todo").rstrip("/")


def resource_url() -> str:
    base_url = public_base_url()
    if not base_url:
        raise RuntimeError("PUBLIC_BASE_URL is required when MCP_AUTH_PASSWORD is set.")
    return f"{base_url}{oauth_base_path()}"


def _password() -> str:
    return os.environ.get("MCP_AUTH_PASSWORD", "")


def _base64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).decode("ascii").rstrip("=")


def _base64url_decode(data: str) -> bytes:
    return base64.urlsafe_b64decode(data + "=" * (-len(data) % 4))


def _service_slug(name: str) -> str:
    slug = "".join(ch.lower() if ch.isalnum() else "-" for ch in name).strip("-")
    while "--" in slug:
        slug = slug.replace("--", "-")
    return slug or "mcp"


def _sign_payload(payload: str) -> str:
    digest = hmac.new(_password().encode("utf-8"), payload.encode("utf-8"), hashlib.sha256).digest()
    return _base64url_encode(digest)


def issue_access_token() -> str:
    now = int(time.time())
    payload = _base64url_encode(json.dumps({"iat": now, "exp": now + ACCESS_TOKEN_TTL_SECONDS}).encode("utf-8"))
    return f"mcp.{payload}.{_sign_payload(payload)}"


def verify_access_token(token: str) -> bool:
    parts = token.split(".")
    if len(parts) != 3 or parts[0] != "mcp":
        return False
    expected = _sign_payload(parts[1])
    if not hmac.compare_digest(expected, parts[2]):
        return False
    try:
        payload = json.loads(_base64url_decode(parts[1]))
    except (ValueError, json.JSONDecodeError):
        return False
    return isinstance(payload.get("exp"), int) and payload["exp"] > int(time.time())


def _cleanup_codes() -> None:
    now = time.time()
    for code, item in list(codes.items()):
        if item.expires < now:
            del codes[code]


def _read_json_body(body: bytes) -> dict[str, Any]:
    if not body:
        return {}
    try:
        parsed = json.loads(body)
    except json.JSONDecodeError:
        return {}
    return parsed if isinstance(parsed, dict) else {}


async def oauth_authorization_server(_request: Request) -> JSONResponse:
    url = resource_url()
    return JSONResponse(
        {
            "issuer": url,
            "authorization_endpoint": f"{url}/oauth/authorize",
            "token_endpoint": f"{url}/oauth/token",
            "registration_endpoint": f"{url}/oauth/register",
            "response_types_supported": ["code"],
            "grant_types_supported": ["authorization_code"],
            "code_challenge_methods_supported": ["S256", "plain"],
            "token_endpoint_auth_methods_supported": ["none"],
            "scopes_supported": [],
        }
    )


async def oauth_protected_resource(_request: Request) -> JSONResponse:
    url = resource_url()
    return JSONResponse(
        {
            "resource": url,
            "authorization_servers": [url],
            "bearer_methods_supported": ["header"],
        }
    )


async def oauth_register(request: Request) -> JSONResponse:
    body = _read_json_body(await request.body())
    redirect_uris = [uri for uri in body.get("redirect_uris", []) if isinstance(uri, str) and uri]
    if not redirect_uris:
        return JSONResponse(
            {"error": "invalid_client_metadata", "error_description": "redirect_uris is required"},
            status_code=400,
        )

    name = service_name()
    client_id = f"{_service_slug(name)}-{secrets.token_hex(16)}"
    issued_at = int(time.time())
    clients[client_id] = OAuthClient(
        redirect_uris=redirect_uris,
        client_name=body.get("client_name") if isinstance(body.get("client_name"), str) else None,
        issued_at=issued_at,
    )

    return JSONResponse(
        {
            "client_id": client_id,
            "client_id_issued_at": issued_at,
            "client_secret_expires_at": 0,
            "redirect_uris": redirect_uris,
            "grant_types": ["authorization_code"],
            "response_types": ["code"],
            "token_endpoint_auth_method": "none",
            "client_name": body.get("client_name") if isinstance(body.get("client_name"), str) else name,
        },
        status_code=201,
    )


def _hidden(query: dict[str, str], name: str) -> str:
    value = query.get(name)
    if not value:
        return ""
    return f'<input type="hidden" name="{name}" value="{html.escape(value, quote=True)}">'


async def oauth_authorize_get(request: Request) -> HTMLResponse:
    query = dict(request.query_params)
    name = html.escape(service_name())
    hidden = "".join(
        _hidden(query, key)
        for key in ["redirect_uri", "state", "code_challenge", "code_challenge_method", "client_id"]
    )
    error = '<div class="err">密码错误，请重试</div>' if query.get("error") else ""
    return HTMLResponse(
        f"""<!doctype html>
<html lang="zh"><head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{name} · 授权</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{min-height:100vh;display:flex;align-items:center;justify-content:center;background:#fff2f9;font-family:system-ui,-apple-system,"PingFang SC","Microsoft YaHei UI",sans-serif}}
.card{{background:#fff;border:1px solid #f3dce9;border-radius:14px;padding:32px 28px;box-shadow:0 4px 20px rgba(180,120,160,.1);max-width:360px;width:100%}}
h1{{font-size:17px;font-weight:700;color:#3a3340;margin-bottom:6px}}
p{{font-size:13px;color:#8a7d8f;margin-bottom:22px}}
label{{font-size:13px;color:#3a3340;display:block;margin-bottom:6px}}
input[type=password]{{width:100%;padding:10px 12px;border:1px solid #f3dce9;border-radius:8px;font-size:14px;outline:none;transition:border .15s}}
input[type=password]:focus{{border-color:#e96ba8}}
button{{margin-top:14px;width:100%;padding:11px;background:#e96ba8;color:#fff;border:none;border-radius:8px;font-size:14px;font-weight:600;cursor:pointer;transition:filter .15s}}
button:hover{{filter:brightness(1.07)}}
.err{{margin-top:12px;font-size:13px;color:#e96ba8;text-align:center}}
</style>
</head><body>
<div class="card">
  <h1>{name}</h1>
  <p>请输入部署时设置的密码以授权访问</p>
  <form method="POST" action="{oauth_base_path()}/oauth/authorize">
    {hidden}
    <label for="pw">密码</label>
    <input id="pw" type="password" name="password" autofocus autocomplete="current-password" required>
    <button type="submit">授权</button>
    {error}
  </form>
</div>
</body></html>"""
    )


async def oauth_authorize_post(request: Request) -> Response:
    form: FormData = await request.form()
    body = {key: str(value) for key, value in form.items()}
    if body.get("password") != _password():
        params = urlencode({**body, "error": "1"})
        return RedirectResponse(f"{oauth_base_path()}/oauth/authorize?{params}", status_code=303)
    redirect_uri = body.get("redirect_uri")
    if not redirect_uri:
        return JSONResponse({"error": "invalid_request", "error_description": "redirect_uri is required"}, status_code=400)
    client_id = body.get("client_id")
    if client_id and client_id in clients and redirect_uri not in clients[client_id].redirect_uris:
        return JSONResponse(
            {"error": "invalid_request", "error_description": "redirect_uri is not registered"},
            status_code=400,
        )

    _cleanup_codes()
    code = secrets.token_hex(16)
    codes[code] = OAuthCode(token=issue_access_token(), expires=time.time() + CODE_TTL_SECONDS)
    separator = "&" if "?" in redirect_uri else "?"
    params = {"code": code}
    if body.get("state"):
        params["state"] = body["state"]
    return RedirectResponse(f"{redirect_uri}{separator}{urlencode(params)}", status_code=303)


async def oauth_token(request: Request) -> JSONResponse:
    content_type = request.headers.get("content-type", "")
    if "application/json" in content_type:
        body = _read_json_body(await request.body())
    else:
        form = await request.form()
        body = {key: str(value) for key, value in form.items()}
    code = body.get("code")
    if not isinstance(code, str):
        return JSONResponse({"error": "invalid_request", "error_description": "code is required"}, status_code=400)
    _cleanup_codes()
    entry = codes.pop(code, None)
    if not entry:
        return JSONResponse({"error": "invalid_grant"}, status_code=400)
    return JSONResponse(
        {
            "access_token": entry.token,
            "token_type": "Bearer",
            "expires_in": ACCESS_TOKEN_TTL_SECONDS,
        }
    )


def oauth_routes() -> list[Route]:
    base = oauth_base_path()
    return [
        Route(f"{base}/.well-known/oauth-authorization-server", oauth_authorization_server, methods=["GET"]),
        Route(f"{base}/.well-known/oauth-protected-resource", oauth_protected_resource, methods=["GET"]),
        Route(f"{base}/oauth/register", oauth_register, methods=["POST"]),
        Route(f"{base}/oauth/authorize", oauth_authorize_get, methods=["GET"]),
        Route(f"{base}/oauth/authorize", oauth_authorize_post, methods=["POST"]),
        Route(f"{base}/oauth/token", oauth_token, methods=["POST"]),
    ]


class OAuthProtectedASGI:
    def __init__(self, app: Callable[[dict[str, Any], Callable[[], Awaitable[dict[str, Any]]], Callable[[dict[str, Any]], Awaitable[None]]], Awaitable[None]]):
        self.app = app

    async def __call__(
        self,
        scope: dict[str, Any],
        receive: Callable[[], Awaitable[dict[str, Any]]],
        send: Callable[[dict[str, Any]], Awaitable[None]],
    ) -> None:
        if not auth_enabled() or scope.get("type") != "http":
            await self.app(scope, receive, send)
            return

        headers = {key.decode("latin1").lower(): value.decode("latin1") for key, value in scope.get("headers", [])}
        auth = headers.get("authorization", "")
        token = auth[7:] if auth.startswith("Bearer ") else ""
        if verify_access_token(token):
            await self.app(scope, receive, send)
            return

        url = resource_url()
        response = JSONResponse({"error": "unauthorized"}, status_code=401)
        response.headers["WWW-Authenticate"] = f'Bearer resource_metadata="{url}/.well-known/oauth-protected-resource"'
        await response(scope, receive, send)


def protect_app(app: Starlette, mcp_path: str) -> Starlette:
    if not auth_enabled():
        return app
    app.routes.extend(oauth_routes())
    for route in app.routes:
        if getattr(route, "path", None) == mcp_path:
            route.app = OAuthProtectedASGI(route.app)  # type: ignore[attr-defined]
            break
    return app
