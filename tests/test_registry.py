from __future__ import annotations

from dataclasses import replace

from outlook_mcp.errors import InternalError
from outlook_mcp.models import SendResult
from outlook_mcp.server import build_registry
from outlook_mcp.tool_specs import TOOL_SPECS


def test_registry_knows_extended_tools(client, settings) -> None:
    registry = build_registry(settings=settings, client=client)

    payload, is_error = registry.call("search_contacts", {"query": "ivan"})
    assert is_error is False
    assert payload[0]["id"] == "contact-1"

    payload, is_error = registry.call(
        "list_calendars",
        {},
    )
    assert is_error is False
    assert payload[0]["is_default"] is True


def test_registry_handles_unknown_tool(client, settings) -> None:
    registry = build_registry(settings=settings, client=client)
    payload, is_error = registry.call("nope", {})
    assert is_error is True
    assert payload["error"] == "not_found"


def test_send_draft_registry_uses_send_result_schema() -> None:
    spec = next(spec for spec in TOOL_SPECS if spec.name == "send_draft")

    assert spec.response_model is SendResult


def test_registry_does_not_log_raw_unexpected_exception(client, settings, caplog) -> None:
    registry = build_registry(settings=settings, client=client)
    secret_detail = "mail.internal.example user@example.com"

    def fail(_client, _arguments):
        raise RuntimeError(secret_detail)

    registry._specs["ping_exchange"] = replace(registry._specs["ping_exchange"], handler=fail)
    payload, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert payload["error"] == "internal_error"
    assert secret_detail not in caplog.text
    assert "exception_type=RuntimeError" in caplog.text


def test_registry_logs_the_root_cause_of_a_wrapped_internal_error(client, settings, caplog) -> None:
    # The backend maps an unexpected exception to InternalError raised `from` the
    # original; the log must point at the original bug, not at the wrapper.
    registry = build_registry(settings=settings, client=client)

    def buggy_backend_call():
        raise AttributeError("'NoneType' object has no attribute 'id'")

    def fail(_client, _arguments):
        try:
            buggy_backend_call()
        except AttributeError as exc:
            raise InternalError() from exc

    registry._specs["ping_exchange"] = replace(registry._specs["ping_exchange"], handler=fail)
    payload, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert payload["error"] == "internal_error"
    assert "exception_type=AttributeError" in caplog.text
    assert "buggy_backend_call" in caplog.text
    assert "NoneType" not in caplog.text


def test_registry_validates_success_payload_against_response_model(client, settings) -> None:
    registry = build_registry(settings=settings, client=client)

    def invalid_ping(_client, _arguments):
        return {"status": "broken"}

    registry._specs["ping_exchange"] = replace(
        registry._specs["ping_exchange"], handler=invalid_ping
    )
    payload, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert payload["error"] == "internal_error"


def test_registry_exposes_exactly_49_tools() -> None:
    names = {spec.name for spec in TOOL_SPECS}
    assert len(TOOL_SPECS) == len(names) == 49
    assert {
        "search_emails",
        "get_emails",
        "create_draft",
        "create_reply_draft",
        "list_room_lists",
        "list_rooms",
    } <= names
    assert not names & {
        "list_emails",
        "get_email",
        "move_email",
        "copy_email",
        "delete_email",
        "mark_email",
        "categorize_email",
        "delete_event",
        "respond_to_invite",
    }
