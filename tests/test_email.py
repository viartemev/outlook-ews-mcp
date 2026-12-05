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


def test_get_attachment_returns_content_inline_without_save_path(registry) -> None:
    """No save_path means no local file access at all, so it needs no
    EXCHANGE_ATTACHMENT_ROOT."""
    result, is_error = registry.call(
        "get_attachment", {"email_id": "email-1", "attachment_id": "attachment-1"}
    )
    assert is_error is False
    assert result["content_base64"] == "aGVsbG8="
    assert result["saved_path"] is None
