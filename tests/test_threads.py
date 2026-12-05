from __future__ import annotations

from datetime import UTC, datetime
from types import SimpleNamespace

import pytest
from exchangelib import HTMLBody
from exchangelib.errors import (
    ErrorAccessDenied,
    ErrorInvalidRestriction,
    ErrorTimeoutExpired,
    ErrorUnsupportedPathForQuery,
    ErrorUnsupportedQueryFilter,
    RateLimitError,
    UnauthorizedError,
)
from exchangelib.fields import InvalidFieldForVersion

from outlook_mcp.errors import APIError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.exchange_client.email import normalize_subject
from outlook_mcp.models import GetThreadRequest


def _message(item_id: str, subject: str, hour: int, body: str = "") -> SimpleNamespace:
    return SimpleNamespace(
        id=item_id,
        subject=subject,
        datetime_received=datetime(2026, 4, 7, hour, 0, tzinfo=UTC),
        conversation_id=SimpleNamespace(id="conv-1"),
        text_body=body,
        body=body,
        is_read=True,
        has_attachments=False,
        importance="Normal",
        categories=[],
        author=None,
        to_recipients=[],
        cc_recipients=[],
        bcc_recipients=[],
        attachments=[],
        headers=[],
    )


class FakeQuerySet:
    """Just enough of an exchangelib queryset for _thread_items: only + order_by
    + slicing."""

    def __init__(self, items: list) -> None:
        self.items = items
        self.only_fields: tuple = ()

    def only(self, *fields) -> FakeQuerySet:
        self.only_fields = fields
        return self

    def order_by(self, *fields) -> FakeQuerySet:
        return self

    def __getitem__(self, key):
        return self.items[key]


class StubThreadBackend(EWSExchangeBackend):
    """Real get_thread logic with only the three EWS round trips replaced.

    The stub items already carry their bodies, so the body fetch is an identity;
    _fetch_thread_bodies has its own tests against a fake account.fetch."""

    def __init__(self, settings, items_by_folder: dict[str, list], anchor=None) -> None:
        super().__init__(settings)
        # No server version: the body projection asks for text_body + unique_body.
        self._account = SimpleNamespace()
        self._items_by_folder = items_by_folder
        self._anchor = anchor

    def _resolve_folder(self, value):
        return value

    def _fetch_item(self, item_id, folder=None, expected_type=None, **kwargs):
        return self._anchor

    def _thread_items(self, folder, conversation_id, subject, limit):
        return list(self._items_by_folder.get(folder, []))

    def _fetch_thread_bodies(self, selected, anchor):
        return selected


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("Re: Quarterly report", "Quarterly report"),
        ("RE: FW: Quarterly report", "Quarterly report"),
        ("Re[2]: Quarterly report", "Quarterly report"),
        ("Ответ: Квартальный отчёт", "Квартальный отчёт"),
        ("ПЕРЕСЛ: Квартальный отчёт", "Квартальный отчёт"),
        ("Quarterly report", "Quarterly report"),
        ("Re: Incident: disk full", "Incident: disk full"),
        ("", ""),
        (None, ""),
    ],
)
def test_normalize_subject(raw, expected) -> None:
    assert normalize_subject(raw) == expected


def test_get_thread_orders_oldest_first_and_merges_folders(settings) -> None:
    anchor = _message("email-2", "Re: Hello", 11)
    backend = StubThreadBackend(
        settings,
        {
            "inbox": [_message("email-3", "Re: Hello", 12), _message("email-1", "Hello", 10)],
            "sent": [_message("email-2", "Re: Hello", 11)],
        },
        anchor=anchor,
    )

    thread = backend.get_thread(GetThreadRequest(id="email-2"))

    assert [message.id for message in thread.messages] == ["email-1", "email-2", "email-3"]
    assert thread.conversation_id == "conv-1"
    assert thread.subject == "Hello"
    assert thread.message_count == 3
    assert thread.truncated is False


def test_get_thread_deduplicates_a_message_seen_in_two_folders(settings) -> None:
    duplicate = _message("email-1", "Hello", 10)
    backend = StubThreadBackend(
        settings,
        {"inbox": [duplicate], "archive": [_message("email-1", "Hello", 10)]},
        anchor=duplicate,
    )

    thread = backend.get_thread(GetThreadRequest(id="email-1", folders=["inbox", "archive"]))

    assert [message.id for message in thread.messages] == ["email-1"]


def test_get_thread_keeps_the_newest_messages_when_truncating(settings) -> None:
    anchor = _message("email-1", "Hello", 10)
    backend = StubThreadBackend(
        settings,
        {
            "inbox": [
                _message("email-1", "Hello", 10),
                _message("email-2", "Re: Hello", 11),
                _message("email-3", "Re: Hello", 12),
            ]
        },
        anchor=anchor,
    )

    thread = backend.get_thread(GetThreadRequest(id="email-1", folders=["inbox"], limit=2))

    assert [message.id for message in thread.messages] == ["email-2", "email-3"]
    assert thread.truncated is True
    assert thread.message_count == 2


def test_get_thread_returns_only_the_new_text_of_each_message(settings) -> None:
    """Every reply quotes the ones before it, so full bodies grow quadratically
    with the thread: the thread itself already carries the history."""
    quoted = "Thanks, done.\n\n> Can you send the report?\n> Sure, tomorrow."
    reply = _message("email-2", "Re: Report", 11, body=quoted)
    reply.unique_body = "Thanks, done."
    reply.body = HTMLBody(f"<p>{quoted}</p>")
    backend = StubThreadBackend(settings, {"inbox": [reply]}, anchor=reply)

    [message] = backend.get_thread(GetThreadRequest(id="email-2", folders=["inbox"])).messages

    assert message.body_text == "Thanks, done."
    assert message.body_html is None


def test_get_thread_shares_one_body_budget_and_spends_it_on_the_newest_first(settings) -> None:
    """Without a shared budget a 100-message thread could return up to 100 full
    bodies. When the budget runs out, the oldest bodies give way, the same end
    `limit` cuts from."""
    messages = [_message(f"email-{hour}", "Hello", hour, body="x" * 40_000) for hour in (9, 10, 11)]
    backend = StubThreadBackend(settings, {"inbox": messages}, anchor=messages[0])

    thread = backend.get_thread(GetThreadRequest(id="email-9", folders=["inbox"]))

    oldest, middle, newest = thread.messages
    assert sum(len(message.body_text) for message in thread.messages) == 100_000
    assert (len(newest.body_text), newest.truncated) == (40_000, False)
    assert (len(middle.body_text), middle.truncated) == (40_000, False)
    assert (len(oldest.body_text), oldest.truncated) == (20_000, True)


def test_get_thread_fetches_the_anchor_without_mime_or_html(settings) -> None:
    """A bare GetItem downloads ~100 fields per message, MIME content included."""
    anchor = _message("email-1", "Hello", 10)
    fetches: list[dict] = []

    class RecordingBackend(StubThreadBackend):
        def _fetch_item(self, item_id, folder=None, expected_type=None, **kwargs):
            fetches.append(kwargs)
            return anchor

    backend = RecordingBackend(settings, {}, anchor=anchor)

    backend.get_thread(GetThreadRequest(id="email-1", folders=["inbox"]))

    [kwargs] = fetches
    assert "unique_body" in kwargs["only_fields"]
    assert not {"mime_content", "body", "headers"} & set(kwargs["only_fields"])


def test_get_thread_always_contains_the_message_it_was_asked_about(settings) -> None:
    """The anchor may sit in a folder outside `folders` (Archive, a custom folder).
    Returning an empty thread for a message we are holding is simply wrong."""

    class NoMatchBackend(StubThreadBackend):
        def _thread_items(self, folder, conversation_id, subject, limit):
            return []

    anchor = _message("email-1", "Hello", 10)
    backend = NoMatchBackend(settings, {}, anchor=anchor)

    thread = backend.get_thread(GetThreadRequest(id="email-1", folders=["inbox"]))

    assert [message.id for message in thread.messages] == ["email-1"]
    assert thread.message_count == 1


def test_get_thread_requires_exactly_one_selector() -> None:
    with pytest.raises(ValueError, match="exactly one of id or conversation_id"):
        GetThreadRequest.model_validate({})

    with pytest.raises(ValueError, match="exactly one of id or conversation_id"):
        GetThreadRequest.model_validate({"id": "email-1", "conversation_id": "conv-1"})


def test_thread_items_falls_back_to_subject_when_the_restriction_is_rejected(settings) -> None:
    """Some servers reject a restriction on item:ConversationId. The fallback is
    lossy, so it only runs once that is known -- and only with a subject to use."""
    backend = EWSExchangeBackend(settings)
    attempted: list[str] = []

    class Folder:
        def filter(self, *args, **kwargs):
            if "conversation_id" in kwargs:
                attempted.append("conversation_id")
                raise ErrorUnsupportedPathForQuery("item:ConversationId")
            attempted.append("subject")
            return FakeQuerySet([_message("email-1", "Hello", 10)])

    items = backend._thread_items(Folder(), "conv-1", "Re: Hello", 20)

    assert attempted == ["conversation_id", "subject"]
    assert [item.id for item in items] == ["email-1"]


def test_thread_lookup_by_conversation_id_alone_does_not_silently_return_nothing(
    settings,
) -> None:
    """With no anchor there is no subject to fall back to. Answering "this
    conversation has no messages" would be a wrong answer, not a partial one."""
    backend = EWSExchangeBackend(settings)

    class RejectingFolder:
        def filter(self, *args, **kwargs):
            raise ErrorUnsupportedPathForQuery("item:ConversationId")

    with pytest.raises(APIError):
        backend._thread_items(RejectingFolder(), "conv-1", None, 20)


def test_thread_items_drops_subjects_that_merely_embed_the_normalised_one(settings) -> None:
    backend = EWSExchangeBackend(settings)
    matches = [
        _message("email-1", "Re: Hello", 10),
        _message("email-2", "Hello there, unrelated", 11),
    ]

    class Folder:
        def filter(self, *args, **kwargs):
            return FakeQuerySet(matches)

    items = backend._thread_items(Folder(), None, "Hello", 20)

    assert [item.id for item in items] == ["email-1"]


@pytest.mark.parametrize(
    ("failure", "expected_code"),
    [
        (ErrorTimeoutExpired("the operation timed out"), "timeout"),
        (RateLimitError("throttled", wait=60), "exchange_unavailable"),
        (UnauthorizedError("bad credentials"), "auth_failed"),
        (ErrorAccessDenied("no rights to this folder"), "permission_denied"),
    ],
)
def test_a_transient_failure_is_reported_instead_of_falling_back(
    settings, failure, expected_code
) -> None:
    """The subject fallback exists for servers that cannot express the
    ConversationId restriction at all. A timeout, a throttle or an auth failure
    says nothing about that, and a fallback that happens to succeed would hand
    back an incomplete thread with no sign the real query never ran."""
    backend = EWSExchangeBackend(settings)
    attempted: list[str] = []

    class Folder:
        def filter(self, *args, **kwargs):
            if "conversation_id" in kwargs:
                attempted.append("conversation_id")
                raise failure
            attempted.append("subject")
            return FakeQuerySet([_message("email-1", "Hello", 10)])

    with pytest.raises(APIError) as excinfo:
        backend._thread_items(Folder(), "conv-1", "Re: Hello", 20)

    assert excinfo.value.code == expected_code
    assert attempted == ["conversation_id"], "must not reach the subject fallback"


@pytest.mark.parametrize(
    "failure",
    [
        ErrorInvalidRestriction("restriction is invalid"),
        ErrorUnsupportedPathForQuery("item:ConversationId"),
        ErrorUnsupportedQueryFilter("filter not supported"),
        InvalidFieldForVersion("conversation_id is not supported on this server version"),
    ],
)
def test_only_an_unsupported_restriction_triggers_the_subject_fallback(settings, failure) -> None:
    backend = EWSExchangeBackend(settings)
    attempted: list[str] = []

    class Folder:
        def filter(self, *args, **kwargs):
            if "conversation_id" in kwargs:
                attempted.append("conversation_id")
                raise failure
            attempted.append("subject")
            return FakeQuerySet([_message("email-1", "Hello", 10)])

    items = backend._thread_items(Folder(), "conv-1", "Re: Hello", 20)

    assert attempted == ["conversation_id", "subject"]
    assert [item.id for item in items] == ["email-1"]
