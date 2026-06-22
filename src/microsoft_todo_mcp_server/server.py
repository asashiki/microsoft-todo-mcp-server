"""Microsoft To Do MCP Server — manage task lists, tasks, and checklist items via Graph API."""

import argparse
import asyncio
import json
import logging
import os
import sys
from pathlib import Path

from azure.identity import (
    AuthenticationRecord,
    DeviceCodeCredential,
    InteractiveBrowserCredential,
    TokenCachePersistenceOptions,
)
from kiota_abstractions.base_request_configuration import RequestConfiguration
from kiota_authentication_azure.azure_identity_authentication_provider import AzureIdentityAuthenticationProvider
from mcp.server.fastmcp import FastMCP
from mcp.types import ToolAnnotations
from msgraph.generated.models.body_type import BodyType
from msgraph.generated.models.checklist_item import ChecklistItem as GraphChecklistItem
from msgraph.generated.models.date_time_time_zone import DateTimeTimeZone
from msgraph.generated.models.importance import Importance
from msgraph.generated.models.item_body import ItemBody
from msgraph.generated.models.task_status import TaskStatus
from msgraph.generated.models.todo_task import TodoTask
from msgraph.generated.models.todo_task_list import TodoTaskList
from msgraph.generated.users.item.todo.lists.item.tasks.tasks_request_builder import TasksRequestBuilder
from msgraph.graph_request_adapter import GraphRequestAdapter
from msgraph.graph_service_client import GraphServiceClient
from platformdirs import user_config_dir
from pydantic import BaseModel, Field

from microsoft_todo_mcp_server.oauth import auth_enabled, protect_app

# Well-known Microsoft Graph Command Line Tools client ID (first-party, multi-tenant)
GRAPH_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

GRAPH_SCOPES = [
    "Tasks.ReadWrite",
    "User.Read",
]

CONFIG_DIR = Path(user_config_dir("microsoft-todo-mcp-server"))
AUTH_RECORD_PATH = CONFIG_DIR / "auth-record.json"
AUTH_MODE = os.environ.get("MS_TODO_AUTH_MODE", "browser")
AUTH_ALLOW_PROMPT = True


def _configure_logging() -> None:
    logging.getLogger("azure").setLevel(logging.WARNING)
    logging.getLogger("azure.core.pipeline.policies.http_logging_policy").setLevel(logging.WARNING)
    logging.getLogger("msal").setLevel(logging.WARNING)


def _split_env_list(name: str) -> list[str] | None:
    value = os.environ.get(name)
    if not value:
        return None
    return [item.strip() for item in value.split(",") if item.strip()]


def _load_auth_record(tenant_id: str) -> AuthenticationRecord | None:
    try:
        data = json.loads(AUTH_RECORD_PATH.read_text())
        if tenant_id in {"common", "organizations", "consumers"}:
            data["tenantId"] = tenant_id
        return AuthenticationRecord.deserialize(json.dumps(data))
    except (FileNotFoundError, ValueError):
        return None


def _save_auth_record(record: AuthenticationRecord) -> None:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    AUTH_RECORD_PATH.write_text(record.serialize())


_client: GraphServiceClient | None = None


async def get_client() -> GraphServiceClient:
    global _client
    if _client is not None:
        return _client

    tenant_id = os.environ.get("AZURE_TENANT_ID", "common")

    auth_record = _load_auth_record(tenant_id)
    cache_persistence_options = TokenCachePersistenceOptions(
        name="microsoft-todo-mcp-server",
        allow_unencrypted_storage=True,
    )

    if AUTH_MODE == "device-code":
        credential = DeviceCodeCredential(
            tenant_id=tenant_id,
            client_id=GRAPH_CLIENT_ID,
            authentication_record=auth_record,
            cache_persistence_options=cache_persistence_options,
            prompt_callback=_print_device_code_prompt,
            disable_automatic_authentication=not AUTH_ALLOW_PROMPT,
        )
    else:
        credential = InteractiveBrowserCredential(
            tenant_id=tenant_id,
            client_id=GRAPH_CLIENT_ID,
            redirect_uri="http://localhost:8400",
            authentication_record=auth_record,
            cache_persistence_options=cache_persistence_options,
            disable_automatic_authentication=not AUTH_ALLOW_PROMPT,
        )

    if auth_record is None:
        new_record = await asyncio.to_thread(credential.authenticate, scopes=GRAPH_SCOPES)
        _save_auth_record(new_record)

    auth_provider = AzureIdentityAuthenticationProvider(credential, scopes=GRAPH_SCOPES, is_cae_enabled=False)
    _client = GraphServiceClient(request_adapter=GraphRequestAdapter(auth_provider))
    return _client


def _print_device_code_prompt(verification_uri: str, user_code: str, expires_on: object) -> None:
    print(
        f"Open {verification_uri} and enter code {user_code}. Code expires at {expires_on}.",
        file=sys.stderr,
        flush=True,
    )


# --- Pydantic result models ---


class TaskListResult(BaseModel):
    id: str
    display_name: str


class ListTaskListsResult(BaseModel):
    task_lists: list[TaskListResult]


class TaskResult(BaseModel):
    id: str
    title: str
    status: str
    importance: str
    body_content: str | None
    body_content_type: str | None
    due_date: str | None
    created_at: str
    completed_at: str | None


class ListTasksResult(BaseModel):
    tasks: list[TaskResult]
    count: int | None = Field(default=None, description="Total number of matching tasks (requires $count=true).")
    next_link: str | None = Field(
        default=None,
        description="Pagination link indicating more results are available. Use 'skip' to fetch the next page.",
    )


class ChecklistItemResult(BaseModel):
    id: str
    display_name: str
    is_checked: bool


class ListChecklistItemsResult(BaseModel):
    checklist_items: list[ChecklistItemResult]


class DeleteResult(BaseModel):
    message: str


# --- Helpers ---


def _task_to_result(task: TodoTask) -> TaskResult:
    body_content = None
    body_content_type = None
    if task.body:
        body_content = task.body.content
        body_content_type = task.body.content_type.value if task.body.content_type else None

    due_date = None
    if task.due_date_time:
        due_date = task.due_date_time.date_time

    completed_at = None
    if task.completed_date_time:
        completed_at = task.completed_date_time.date_time

    return TaskResult(
        id=task.id or "",
        title=task.title or "",
        status=task.status.value if task.status else "notStarted",
        importance=task.importance.value if task.importance else "normal",
        body_content=body_content,
        body_content_type=body_content_type,
        due_date=due_date,
        created_at=task.created_date_time.isoformat() if task.created_date_time else "",
        completed_at=completed_at,
    )


def _checklist_to_result(item: GraphChecklistItem) -> ChecklistItemResult:
    return ChecklistItemResult(
        id=item.id or "",
        display_name=item.display_name or "",
        is_checked=item.is_checked if item.is_checked is not None else False,
    )


# --- FastMCP server ---

mcp = FastMCP("microsoft-todo-mcp-server")


# --- Task List tools ---


@mcp.tool(
    title="List task lists",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def list_task_lists() -> ListTaskListsResult:
    """List all Microsoft To Do task lists."""
    client = await get_client()
    result = await client.me.todo.lists.get()
    task_lists = []
    if result and result.value:
        for tl in result.value:
            task_lists.append(
                TaskListResult(
                    id=tl.id or "",
                    display_name=tl.display_name or "",
                )
            )
    return ListTaskListsResult(task_lists=task_lists)


@mcp.tool(
    title="Create task list",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def create_task_list(display_name: str) -> TaskListResult:
    """Create a new Microsoft To Do task list."""
    client = await get_client()
    body = TodoTaskList(display_name=display_name)
    result = await client.me.todo.lists.post(body)
    if not result:
        raise RuntimeError("Failed to create task list.")
    return TaskListResult(
        id=result.id or "",
        display_name=result.display_name or "",
    )


@mcp.tool(
    title="Update task list",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def update_task_list(list_id: str, display_name: str) -> TaskListResult:
    """Update the display name of a Microsoft To Do task list."""
    client = await get_client()
    body = TodoTaskList(display_name=display_name)
    result = await client.me.todo.lists.by_todo_task_list_id(list_id).patch(body)
    if not result:
        raise RuntimeError("Failed to update task list.")
    return TaskListResult(
        id=result.id or "",
        display_name=result.display_name or "",
    )


@mcp.tool(
    title="Delete task list",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=True,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def delete_task_list(list_id: str) -> DeleteResult:
    """Delete a Microsoft To Do task list and all its tasks."""
    client = await get_client()
    await client.me.todo.lists.by_todo_task_list_id(list_id).delete()
    return DeleteResult(message=f"Task list '{list_id}' deleted successfully.")


# --- Task tools ---


@mcp.tool(
    title="List tasks",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def list_tasks(
    list_id: str,
    top: int = Field(
        default=25,
        description="Maximum number of tasks to return per page.",
        ge=1,
        le=25,
    ),
    skip: int | None = Field(
        default=None,
        description="Number of tasks to skip for pagination. Use with 'top' to page through results.",
        ge=0,
    ),
    orderby: list[str] | None = Field(
        default=None,
        description="OData $orderby clauses to sort results, e.g. ['createdDateTime desc', 'importance asc'].",
    ),
    filter: str = Field(
        default="status eq 'notStarted'",
        description="OData $filter expression. Defaults to incomplete tasks. Examples: \"status eq 'completed'\", \"contains(title,'meeting')\", \"status eq 'notStarted' and importance eq 'high'\".",
    ),
) -> ListTasksResult:
    """List tasks in a Microsoft To Do task list with pagination and filtering support."""
    client = await get_client()

    query_params = TasksRequestBuilder.TasksRequestBuilderGetQueryParameters(
        top=top,
        skip=skip,
        orderby=orderby,
        filter=filter,
        count=True,
    )
    request_config = RequestConfiguration(query_parameters=query_params)
    request_config.headers.add("ConsistencyLevel", "eventual")

    result = await client.me.todo.lists.by_todo_task_list_id(list_id).tasks.get(request_configuration=request_config)
    tasks = []
    if result and result.value:
        for task in result.value:
            tasks.append(_task_to_result(task))
    return ListTasksResult(
        tasks=tasks,
        count=result.odata_count if result else None,
        next_link=result.odata_next_link if result else None,
    )


@mcp.tool(
    title="Create task",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def create_task(
    list_id: str,
    title: str,
    body: str | None = None,
    due_date: str | None = None,
    importance: str | None = None,
) -> TaskResult:
    """Create a new task in a Microsoft To Do task list. due_date should be YYYY-MM-DD format. importance can be: low, normal, high."""
    client = await get_client()
    task = TodoTask(title=title)

    if body is not None:
        task.body = ItemBody(content=body, content_type=BodyType.Text)

    if due_date is not None:
        task.due_date_time = DateTimeTimeZone(date_time=f"{due_date}T00:00:00.0000000", time_zone="UTC")

    if importance is not None:
        task.importance = Importance(importance)

    result = await client.me.todo.lists.by_todo_task_list_id(list_id).tasks.post(task)
    if not result:
        raise RuntimeError("Failed to create task.")
    return _task_to_result(result)


@mcp.tool(
    title="Update task",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def update_task(
    list_id: str,
    task_id: str,
    title: str | None = None,
    body: str | None = None,
    due_date: str | None = None,
    importance: str | None = None,
    status: str | None = None,
) -> TaskResult:
    """Update a task in a Microsoft To Do task list. Only provided fields are updated."""
    client = await get_client()
    task = TodoTask()

    if title is not None:
        task.title = title

    if body is not None:
        task.body = ItemBody(content=body, content_type=BodyType.Text)

    if due_date is not None:
        task.due_date_time = DateTimeTimeZone(date_time=f"{due_date}T00:00:00.0000000", time_zone="UTC")

    if importance is not None:
        task.importance = Importance(importance)

    if status is not None:
        task.status = TaskStatus(status)

    result = await client.me.todo.lists.by_todo_task_list_id(list_id).tasks.by_todo_task_id(task_id).patch(task)
    if not result:
        raise RuntimeError("Failed to update task.")
    return _task_to_result(result)


@mcp.tool(
    title="Complete task",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def complete_task(list_id: str, task_id: str) -> TaskResult:
    """Mark a Microsoft To Do task as completed."""
    client = await get_client()
    task = TodoTask(status=TaskStatus.Completed)
    result = await client.me.todo.lists.by_todo_task_list_id(list_id).tasks.by_todo_task_id(task_id).patch(task)
    if not result:
        raise RuntimeError("Failed to complete task.")
    return _task_to_result(result)


@mcp.tool(
    title="Delete task",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=True,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def delete_task(list_id: str, task_id: str) -> DeleteResult:
    """Delete a task from a Microsoft To Do task list."""
    client = await get_client()
    await client.me.todo.lists.by_todo_task_list_id(list_id).tasks.by_todo_task_id(task_id).delete()
    return DeleteResult(message=f"Task '{task_id}' deleted successfully.")


# --- Checklist item tools ---


@mcp.tool(
    title="List checklist items",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=True,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def list_checklist_items(list_id: str, task_id: str) -> ListChecklistItemsResult:
    """List checklist items (subtasks) of a Microsoft To Do task."""
    client = await get_client()
    result = (
        await client.me.todo.lists.by_todo_task_list_id(list_id).tasks.by_todo_task_id(task_id).checklist_items.get()
    )
    items = []
    if result and result.value:
        for item in result.value:
            items.append(_checklist_to_result(item))
    return ListChecklistItemsResult(checklist_items=items)


@mcp.tool(
    title="Create checklist item",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def create_checklist_item(list_id: str, task_id: str, display_name: str) -> ChecklistItemResult:
    """Add a checklist item (subtask) to a Microsoft To Do task."""
    client = await get_client()
    body = GraphChecklistItem(display_name=display_name)
    result = (
        await client.me.todo.lists.by_todo_task_list_id(list_id)
        .tasks.by_todo_task_id(task_id)
        .checklist_items.post(body)
    )
    if not result:
        raise RuntimeError("Failed to create checklist item.")
    return _checklist_to_result(result)


@mcp.tool(
    title="Update checklist item",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=False,
        idempotentHint=True,
        openWorldHint=False,
    ),
)
async def update_checklist_item(
    list_id: str,
    task_id: str,
    checklist_item_id: str,
    display_name: str | None = None,
    is_checked: bool | None = None,
) -> ChecklistItemResult:
    """Update a checklist item (subtask) of a Microsoft To Do task. Use is_checked to check/uncheck."""
    client = await get_client()
    body = GraphChecklistItem()
    if display_name is not None:
        body.display_name = display_name
    if is_checked is not None:
        body.is_checked = is_checked
    result = (
        await client.me.todo.lists.by_todo_task_list_id(list_id)
        .tasks.by_todo_task_id(task_id)
        .checklist_items.by_checklist_item_id(checklist_item_id)
        .patch(body)
    )
    if not result:
        raise RuntimeError("Failed to update checklist item.")
    return _checklist_to_result(result)


@mcp.tool(
    title="Delete checklist item",
    structured_output=True,
    annotations=ToolAnnotations(
        readOnlyHint=False,
        destructiveHint=True,
        idempotentHint=False,
        openWorldHint=False,
    ),
)
async def delete_checklist_item(list_id: str, task_id: str, checklist_item_id: str) -> DeleteResult:
    """Delete a checklist item (subtask) from a Microsoft To Do task."""
    client = await get_client()
    await (
        client.me.todo.lists.by_todo_task_list_id(list_id)
        .tasks.by_todo_task_id(task_id)
        .checklist_items.by_checklist_item_id(checklist_item_id)
        .delete()
    )
    return DeleteResult(message=f"Checklist item '{checklist_item_id}' deleted successfully.")


def main() -> None:
    global AUTH_ALLOW_PROMPT, AUTH_MODE
    _configure_logging()

    parser = argparse.ArgumentParser(description="Microsoft To Do MCP server")
    parser.add_argument(
        "--transport",
        choices=["stdio", "sse", "streamable-http"],
        default=os.environ.get("MCP_TRANSPORT", "stdio"),
        help="MCP transport to use. Defaults to stdio.",
    )
    parser.add_argument(
        "--host",
        default=os.environ.get("MCP_HOST", mcp.settings.host),
        help="Host to bind for HTTP transports.",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=int(os.environ.get("MCP_PORT", mcp.settings.port)),
        help="Port to bind for HTTP transports.",
    )
    parser.add_argument(
        "--path",
        default=os.environ.get("MCP_PATH", mcp.settings.streamable_http_path),
        help="Path for the streamable HTTP endpoint.",
    )
    parser.add_argument(
        "--auth-mode",
        choices=["browser", "device-code"],
        default=AUTH_MODE,
        help="Authentication flow to use for first login. Use device-code on headless servers.",
    )
    parser.add_argument(
        "--login",
        action="store_true",
        help="Authenticate, cache credentials, and exit without starting the MCP server.",
    )
    parser.add_argument(
        "--allowed-host",
        action="append",
        default=_split_env_list("MCP_ALLOWED_HOSTS"),
        help="Allowed HTTP Host header for DNS rebinding protection. Can be used multiple times.",
    )
    parser.add_argument(
        "--allowed-origin",
        action="append",
        default=_split_env_list("MCP_ALLOWED_ORIGINS"),
        help="Allowed HTTP Origin for DNS rebinding protection. Can be used multiple times.",
    )
    args = parser.parse_args()
    AUTH_MODE = args.auth_mode
    AUTH_ALLOW_PROMPT = args.login or args.transport == "stdio"

    if args.login:
        asyncio.run(get_client())
        print(f"Authentication cache is ready in {CONFIG_DIR}.", file=sys.stderr)
        return

    transport = args.transport
    if transport not in {"stdio", "sse", "streamable-http"}:
        raise ValueError(f"Unsupported transport: {transport}")

    mcp.settings.host = args.host
    mcp.settings.port = args.port
    mcp.settings.streamable_http_path = args.path
    if args.allowed_host:
        mcp.settings.transport_security.allowed_hosts = args.allowed_host
    if args.allowed_origin:
        mcp.settings.transport_security.allowed_origins = args.allowed_origin

    if transport == "streamable-http" and auth_enabled():
        import uvicorn

        app = protect_app(mcp.streamable_http_app(), mcp.settings.streamable_http_path)
        uvicorn.run(
            app,
            host=mcp.settings.host,
            port=mcp.settings.port,
            log_level=mcp.settings.log_level.lower(),
        )
        return

    mcp.run(transport=transport)  # type: ignore[arg-type]


if __name__ == "__main__":
    main()
