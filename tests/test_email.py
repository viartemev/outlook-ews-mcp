from __future__ import annotations


def test_search_emails(registry) -> None:
    result, is_error = registry.call(
        "search_emails", {"folder": "inbox", "limit": 5, "unread_only": True}
    )
    assert is_error is False
    assert result[0]["id"] == "email-1"
    assert result[0]["is_read"] is False


def test_get_emails(registry) -> None:
    result, is_error = registry.call("get_emails", {"ids": ["email-1"]})
    assert is_error is False
    assert result["failed"] == []
    [email] = result["emails"]
    assert email["id"] == "email-1"
    assert email["body_text"] == "Body"
