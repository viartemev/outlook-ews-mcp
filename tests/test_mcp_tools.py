from __future__ import annotations

import anyio
import pytest

from outlook_mcp.mcp_tools import ToolSpec, bind_mcp_tool
from outlook_mcp.models import EmailSummary, InboxRule, SearchContactsRequest, SearchEmailsRequest
from outlook_mcp.server import build_mcp_server, build_registry


@pytest.mark.parametrize(
    "model_name", ["UpdateDraftRequest", "UpdateContactRequest", "UpdateEventRequest"]
)
@pytest.mark.parametrize("extra", [{}, {"body": None}])
def test_fastmcp_preserves_omission(model_name, extra) -> None:
    from mcp.server.fastmcp.tools.base import Tool

    from outlook_mcp import models

    model = getattr(models, model_name)
    if model_name == "UpdateContactRequest" and extra:
        extra = {"company": None}
    captured = []

    def call(name, arguments):
        captured.append(arguments)
        return {}, False

    spec = ToolSpec("patch", "Patch", lambda c, a: None, request_model=model)
    tool = Tool.from_function(bind_mcp_tool(call, spec))
    arguments = {"id": "item-1", **extra}
    anyio.run(lambda: tool.run(arguments))
    assert captured == [arguments]


def test_update_draft_through_fastmcp_preserves_other_fields(client, settings) -> None:
    server = build_mcp_server(settings=settings, client=client)
    tool = server._tool_manager._tools["update_draft"]
    result = anyio.run(lambda: tool.run({"id": "draft-1", "to": ["a@example.com"]}))
    assert not result.isError
    assert result.structuredContent["updated_fields"] == ["to"]


def test_create_reply_draft_is_registered_without_send(client, settings) -> None:
    server = build_mcp_server(settings=settings, client=client)
    tool = server._tool_manager._tools["create_reply_draft"]
    result = anyio.run(lambda: tool.run({"id": "source", "body": "Reply"}))
    assert not result.isError
    assert result.structuredContent["status"] == "draft"
    assert tool.annotations.destructiveHint is False


def test_bind_mcp_tool_exposes_request_schema(client, settings) -> None:
    registry = build_registry(settings=settings, client=client)
    spec = ToolSpec(
        "search_emails",
        "List or search emails in a folder",
        lambda client, arguments: None,
        request_model=SearchEmailsRequest,
        response_model=list[EmailSummary],
    )
    tool_fn = bind_mcp_tool(registry.call, spec)

    from mcp.server.fastmcp.tools.base import Tool

    tool = Tool.from_function(
        tool_fn, name="search_emails", description="List or search emails in a folder"
    )
    schema = tool.parameters

    assert "properties" in schema
    assert "folder" in schema["properties"]
    assert "limit" in schema["properties"]
    assert "kwargs" not in schema["properties"]


def test_bind_mcp_tool_publishes_field_constraints(client, settings) -> None:
    """Regression guard: the dynamic tool signature used to carry only
    field.annotation, so ge/le/min_length constraints on the request model
    never reached the published MCP tool schema."""
    from outlook_mcp.models import SendEmailRequest

    registry = build_registry(settings=settings, client=client)
    spec = ToolSpec(
        "search_emails",
        "List or search emails in a folder",
        lambda client, arguments: None,
        request_model=SearchEmailsRequest,
    )
    tool_fn = bind_mcp_tool(registry.call, spec)

    from mcp.server.fastmcp.tools.base import Tool

    tool = Tool.from_function(
        tool_fn, name="search_emails", description="List or search emails in a folder"
    )
    limit_schema = tool.parameters["properties"]["limit"]

    assert limit_schema["minimum"] == 1
    assert limit_schema["maximum"] == 100

    send_spec = ToolSpec(
        "send_email",
        "Send an email",
        lambda client, arguments: None,
        request_model=SendEmailRequest,
    )
    send_tool_fn = bind_mcp_tool(registry.call, send_spec)
    send_tool = Tool.from_function(send_tool_fn, name="send_email", description="Send an email")

    assert send_tool.parameters["properties"]["to"]["minItems"] == 1


def test_bind_mcp_tool_routes_flat_arguments(client, settings) -> None:
    registry = build_registry(settings=settings, client=client)
    spec = ToolSpec(
        "search_contacts",
        "Search contacts",
        lambda client, arguments: None,
        request_model=SearchContactsRequest,
    )
    tool_fn = bind_mcp_tool(registry.call, spec)
    # Tool functions are coroutines so FastMCP awaits them instead of running
    # blocking Exchange work on the event loop thread.
    result = anyio.run(lambda: tool_fn(query="ivan"))
    assert result.isError is False
    assert result.structuredContent["result"][0]["id"] == "contact-1"


def test_build_mcp_server_registers_typed_tools(client, settings) -> None:
    server = build_mcp_server(settings=settings, client=client)
    search = server._tool_manager._tools["search_emails"].parameters["properties"]
    read = server._tool_manager._tools["get_emails"].parameters["properties"]

    assert "kwargs" not in search
    assert "Defaults to 'inbox'. Use 'all' or '*'" in search["folder"]["description"]
    assert search["preview_chars"]["maximum"] == 500
    assert {"flag_status", "category", "to_name", "importance", "is_read"} <= search.keys()
    assert read["ids"]["minItems"] == 1
    assert read["ids"]["maxItems"] == 50


def test_list_folders_exposes_and_applies_name_filter(client, settings, monkeypatch) -> None:
    requests = []
    list_folders = client.backend.list_folders

    def capture(request):
        requests.append((request.name, request.depth))
        return list_folders(request)

    monkeypatch.setattr(client.backend, "list_folders", capture)
    server = build_mcp_server(settings=settings, client=client)
    tool = next(t for t in anyio.run(server.list_tools) if t.name == "list_folders")
    fields = tool.inputSchema["properties"]
    assert "mailbox root" in fields["parent"]["description"]
    assert "default 2" in fields["depth"]["description"]
    assert "10" in fields["depth"]["description"]
    assert "case-insensitive" in fields["name"]["description"]

    result = anyio.run(server.call_tool, "list_folders", {"name": "Projects"})
    assert not result.isError
    assert result.structuredContent == {"result": []}
    anyio.run(server.call_tool, "list_folders", {})
    anyio.run(server.call_tool, "list_folders", {"name": "Projects", "depth": 0})
    assert requests == [("Projects", 10), (None, 2), ("Projects", 0)]


def test_inbox_rule_schema_explains_folder_ids_and_write_effects(client, settings) -> None:
    server = build_mcp_server(settings=settings, client=client)
    tools = {tool.name: tool for tool in anyio.run(server.list_tools)}
    create = tools["create_inbox_rule"]
    actions = create.inputSchema["$defs"]["CreateInboxRuleActions"]["properties"]
    assert "list_folders" in actions["move_to_folder"]["description"]
    response = InboxRule.model_json_schema()["$defs"]["InboxRuleActions"]["properties"]
    assert "description" not in response["move_to_folder"]
    assert "id: null" in create.description
    assert "list_inbox_rules" in create.description
    for action in ("create", "update", "delete"):
        fields = tools[f"{action}_inbox_rule"].inputSchema["properties"]
        warning = fields["remove_outlook_rule_blob"]["description"]
        assert "default true" in warning
        assert "desktop Outlook" in warning


def test_folder_request_fields_share_lookup_guidance(client, settings) -> None:
    server = build_mcp_server(settings=settings, client=client)
    tools = {tool.name: tool.inputSchema["properties"] for tool in anyio.run(server.list_tools)}
    for tool, field in (
        ("get_thread", "folders"),
        ("list_categories", "folders"),
        ("list_folders", "parent"),
        ("create_folder", "parent"),
        ("rename_folder", "folder"),
        ("delete_folder", "folder"),
        ("search_emails", "folder"),
        ("move_emails", "folder"),
        ("copy_emails", "folder"),
    ):
        description = tools[tool][field]["description"]
        assert "list_folders" in description and "Inbox/Projects" in description


def test_request_field_descriptions_reach_the_published_schema(client, settings) -> None:
    """Field descriptions are the documentation the calling model reads; a binding
    change that dropped them would leave every parameter unexplained."""
    from outlook_mcp.tool_specs import TOOL_SPECS

    server = build_mcp_server(settings=settings, client=client)
    for spec in TOOL_SPECS:
        if spec.request_model is None:
            continue
        properties = server._tool_manager._tools[spec.name].parameters["properties"]
        for name, field in spec.request_model.model_fields.items():
            if field.description is not None:
                assert properties[name].get("description") == field.description, (
                    spec.name,
                    name,
                )

    # Nested models are published under $defs, with their own field descriptions.
    create_event = server._tool_manager._tools["create_event"].parameters
    interval = create_event["$defs"]["RecurrencePattern"]["properties"]["interval"]
    assert "must be 1 for yearly" in interval["description"]


def test_state_replacing_tools_are_marked_destructive(client, settings) -> None:
    server = build_mcp_server(settings=settings, client=client)

    for name in [
        "send_email",
        "reply_email",
        "forward_email",
        "move_emails",
        "mark_emails",
        "send_draft",
        "create_event",
        "update_event",
        "respond_to_invites",
        "update_contact",
    ]:
        assert server._tool_manager._tools[name].annotations.destructiveHint is True

    for name in ["search_emails", "copy_emails", "create_folder", "create_contact"]:
        assert server._tool_manager._tools[name].annotations.destructiveHint is False


def test_registry_rejects_legacy_kwargs_wrapper(client, settings) -> None:
    registry = build_registry(settings=settings, client=client)
    payload, is_error = registry.call("search_contacts", {"kwargs": {"query": "ivan"}})
    assert is_error is True
    assert payload["error"] == "validation_error"
