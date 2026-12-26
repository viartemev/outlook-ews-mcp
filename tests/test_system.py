from __future__ import annotations


def test_ping_exchange(registry) -> None:
    result, is_error = registry.call("ping_exchange")
    assert is_error is False
    assert result["status"] == "ok"
    assert result["latency_ms"] == 42


def test_get_mailbox_info(registry) -> None:
    result, is_error = registry.call("get_mailbox_info")
    assert is_error is False
    assert result["email_address"] == "user@example.com"
    assert result["display_name"] == "Test User"
