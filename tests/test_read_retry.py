from __future__ import annotations

import pytest

from outlook_mcp.config import Settings
from outlook_mcp.errors import APIError
from outlook_mcp.models import AttachmentResult, PingResult, SendResult
from outlook_mcp.server import ToolRegistry


def _settings(**overrides) -> Settings:
    payload = {
        "EXCHANGE_SERVER": "https://mail.example.com/EWS/Exchange.asmx",
        "EXCHANGE_USERNAME": "user@example.com",
        "EXCHANGE_PASSWORD": "secret",
    }
    payload.update(overrides)
    return Settings(_env_file=None, **payload)  # type: ignore[arg-type]


def _registry(backend, **overrides) -> ToolRegistry:
    return ToolRegistry(backend, _settings(**overrides))


def _busy_error() -> APIError:
    # Same shape _map_exception produces for ErrorServerBusy et al under FailFast.
    return APIError("exchange_unavailable", "exchange reported itself busy", retryable=True)


class _FlakyBackend:
    """Fails a fixed number of times with a retryable error, then succeeds."""

    def __init__(self, failures: int) -> None:
        self.failures = failures
        self.calls = 0

    def ping_exchange(self) -> PingResult:
        self.calls += 1
        if self.calls <= self.failures:
            raise _busy_error()
        return PingResult(status="ok", server="mail.example.com", version="2019", latency_ms=1)

    def send_email(self, request) -> SendResult:  # noqa: ANN001
        self.calls += 1
        raise _busy_error()

    def get_attachment(self, request) -> AttachmentResult:  # noqa: ANN001
        self.calls += 1
        raise _busy_error()


class _AlwaysFailsNonRetryable:
    def __init__(self) -> None:
        self.calls = 0

    def ping_exchange(self) -> PingResult:
        self.calls += 1
        raise APIError("validation_error", "bad request", retryable=False)


def test_retry_read_retries_a_busy_read_until_it_succeeds(monkeypatch) -> None:
    monkeypatch.setattr(ToolRegistry, "_RETRY_BASE_SECONDS", 0.001)
    backend = _FlakyBackend(failures=2)
    registry = _registry(backend, EXCHANGE_TIMEOUT=1, EXCHANGE_MAX_RETRY_WAIT_SECONDS=10)

    result, is_error = registry.call("ping_exchange")

    assert is_error is False
    assert result["status"] == "ok"
    assert backend.calls == 3


def test_retry_read_gives_up_once_the_deadline_is_exhausted() -> None:
    backend = _FlakyBackend(failures=999)
    registry = _registry(backend, EXCHANGE_MAX_RETRY_WAIT_SECONDS=0)

    result, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert result["error"] == "exchange_unavailable"
    # A zero-second budget means exactly one attempt, not an unbounded retry loop.
    assert backend.calls == 1


def test_retry_read_does_not_retry_non_retryable_errors() -> None:
    backend = _AlwaysFailsNonRetryable()
    registry = _registry(backend, EXCHANGE_MAX_RETRY_WAIT_SECONDS=5)

    result, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert result["error"] == "validation_error"
    assert backend.calls == 1


@pytest.mark.parametrize(
    ("tool", "arguments"),
    [
        ("send_email", {"to": ["user@example.com"], "subject": "hi", "body": "hi"}),
        # Leaves the mailbox alone, but writes locally: a retry after a partial
        # download could leave an orphaned file behind.
        ("get_attachment", {"email_id": "email-1", "attachment_id": "att-1"}),
    ],
)
def test_tools_that_are_not_read_only_are_never_auto_retried(tool, arguments) -> None:
    """A retryable failure on send/create/delete must surface immediately: retrying
    it could repeat a side effect that already happened on the server before the
    error came back."""
    backend = _FlakyBackend(failures=999)
    registry = _registry(backend, EXCHANGE_MAX_RETRY_WAIT_SECONDS=5)

    result, is_error = registry.call(tool, arguments)

    assert is_error is True
    assert result["error"] == "exchange_unavailable"
    assert backend.calls == 1


def test_retry_does_not_start_an_attempt_without_a_full_timeout_remaining(monkeypatch) -> None:
    clock = [0.0]

    class SlowBusyBackend:
        calls = 0

        def ping_exchange(self):
            self.calls += 1
            clock[0] += 4
            raise _busy_error()

    monkeypatch.setattr("outlook_mcp.server.time.monotonic", lambda: clock[0])
    monkeypatch.setattr(
        "outlook_mcp.server.time.sleep",
        lambda seconds: clock.__setitem__(0, clock[0] + seconds),
    )
    backend = SlowBusyBackend()
    registry = _registry(backend, EXCHANGE_TIMEOUT=4, EXCHANGE_MAX_RETRY_WAIT_SECONDS=5)

    _, is_error = registry.call("ping_exchange")

    assert is_error is True
    assert backend.calls == 1
    assert clock[0] <= 9
