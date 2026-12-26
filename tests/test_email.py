from __future__ import annotations

from outlook_mcp.tools.email import get_attachment, get_emails, search_emails


def test_search_emails(client) -> None:
    result = search_emails(client, {"folder": "inbox", "limit": 5, "unread_only": True})
    assert result[0]["id"] == "email-1"
    assert result[0]["is_read"] is False


def test_get_emails(client) -> None:
    result = get_emails(client, {"ids": ["email-1"]})
    assert result["failed"] == []
    [email] = result["emails"]
    assert email["id"] == "email-1"
    assert email["body_text"] == "Body"


def test_get_attachment_returns_content_inline_without_save_path(client) -> None:
    """No save_path means no local file access at all, so it needs no
    EXCHANGE_ATTACHMENT_ROOT."""
    result = get_attachment(client, {"email_id": "email-1", "attachment_id": "attachment-1"})
    assert result["content_base64"] == "aGVsbG8="
    assert result["saved_path"] is None
