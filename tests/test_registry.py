from __future__ import annotations

from typing import get_type_hints

import pytest

from outlook_mcp.errors import InternalError
from outlook_mcp.exchange_client import ExchangeBackend
from outlook_mcp.models import SendResult
from outlook_mcp.server import build_registry
from outlook_mcp.tool_specs import TOOL_SPECS


def test_registry_knows_extended_tools(fake_backend, settings) -> None:
    registry = build_registry(settings=settings, backend=fake_backend)

    payload, is_error = registry.call("search_contacts", {"query": "ivan"})
    assert is_error is False
    assert payload[0]["id"] == "contact-1"

    payload, is_error = registry.call(
        "list_calendars",
        {},
    )
    assert is_error is False
    assert payload[0]["is_default"] is True


def test_registry_handles_unknown_tool(fake_backend, settings) -> None:
    registry = build_registry(settings=settings, backend=fake_backend)
    payload, is_error = registry.call("nope", {})
    assert is_error is True
    assert payload["error"] == "not_found"


def test_send_draft_registry_uses_send_result_schema() -> None:
    spec = next(spec for spec in TOOL_SPECS if spec.name == "send_draft")

    assert spec.response_model is SendResult


def test_registry_does_not_log_raw_unexpected_exception(fake_backend, settings, caplog) -> None:
    registry = build_registry(settings=settings, backend=fake_backend)
    secret_detail = "mail.internal.example user@example.com"

    def fail():
        raise RuntimeError(secret_detail)

    fake_backend.ping_exchange = fail
    payload, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert payload["error"] == "internal_error"
    assert secret_detail not in caplog.text
    assert "exception_type=RuntimeError" in caplog.text


def test_registry_logs_the_root_cause_of_a_wrapped_internal_error(
    fake_backend, settings, caplog
) -> None:
    # The backend maps an unexpected exception to InternalError raised `from` the
    # original; the log must point at the original bug, not at the wrapper.
    registry = build_registry(settings=settings, backend=fake_backend)

    def buggy_backend_call():
        raise AttributeError("'NoneType' object has no attribute 'id'")

    def fail():
        try:
            buggy_backend_call()
        except AttributeError as exc:
            raise InternalError() from exc

    fake_backend.ping_exchange = fail
    payload, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert payload["error"] == "internal_error"
    assert "exception_type=AttributeError" in caplog.text
    assert "buggy_backend_call" in caplog.text
    assert "NoneType" not in caplog.text


def test_registry_validates_success_payload_against_response_model(fake_backend, settings) -> None:
    registry = build_registry(settings=settings, backend=fake_backend)

    def invalid_ping():
        return {"status": "broken"}

    fake_backend.ping_exchange = invalid_ping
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


@pytest.mark.parametrize("spec", TOOL_SPECS, ids=lambda spec: spec.name)
def test_every_tool_maps_onto_a_backend_method_taking_its_request_model(spec) -> None:
    """ToolRegistry runs the ExchangeBackend method named after the tool, passing
    the validated request_model instance -- or nothing when there is none. A
    renamed method or a mismatched model would only fail at call time."""
    method = getattr(ExchangeBackend, spec.name, None)
    assert callable(method), f"ExchangeBackend has no {spec.name}()"
    hints = get_type_hints(method)
    hints.pop("return", None)
    expected = {} if spec.request_model is None else {"request": spec.request_model}
    assert hints == expected
