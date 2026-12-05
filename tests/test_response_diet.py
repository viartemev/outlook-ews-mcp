"""The response-diet guarantees: listings fetch and return only what a listing
needs, and the heavy parts (bodies, recipient lists, RFC-822 headers) stay on
the read tools that were explicitly asked for them."""

from __future__ import annotations

from datetime import UTC, datetime
from types import SimpleNamespace

import pytest
from exchangelib import CalendarItem, Contact, HTMLBody, Message
from exchangelib.errors import ErrorItemNotFound, UnauthorizedError
from exchangelib.ewsdatetime import EWSTimeZone
from exchangelib.items import MeetingCancellation, MeetingMessage, MeetingRequest, MeetingResponse
from exchangelib.properties import MessageHeader
from exchangelib.version import EXCHANGE_2010, Version

from outlook_mcp.errors import APIError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.exchange_client.calendar import _EVENT_SUMMARY_FIELDS
from outlook_mcp.exchange_client.email import (
    _EMAIL_FULL_FIELDS,
    _EMAIL_SUMMARY_FIELDS,
    _MAIL_ITEM_TYPES,
    _THREAD_CANDIDATE_FIELDS,
)
from outlook_mcp.models import (
    EmailFull,
    EmailSummary,
    GetEmailsRequest,
    GetEventRequest,
    ListEventsRequest,
)


class _EventQuery(list):
    """folder.view() result: list-like, and it records the projection."""

    projected: tuple = ()

    def only(self, *fields):
        _EventQuery.projected = fields
        return self


def _event_item(**kwargs):
    kwargs.setdefault("id", "event-1")
    kwargs.setdefault("subject", "Sync")
    kwargs.setdefault("start", datetime(2026, 4, 13, 9, 0, tzinfo=UTC))
    kwargs.setdefault("end", datetime(2026, 4, 13, 10, 0, tzinfo=UTC))
    kwargs.setdefault("parent_folder_id", SimpleNamespace(id="cal-1"))
    return SimpleNamespace(**kwargs)


def _calendar_backend(settings, folder=None, item=None) -> EWSExchangeBackend:
    backend = EWSExchangeBackend(settings)
    fields = {
        "default_timezone": EWSTimeZone("UTC"),
        "calendar": folder if folder is not None else SimpleNamespace(id="cal-1"),
    }
    if item is not None:
        fields["fetch"] = lambda **kwargs: iter([item])
    backend._account = SimpleNamespace(**fields)
    return backend


# --- field projections --------------------------------------------------------


@pytest.mark.parametrize(
    ("fields", "item_type"),
    [
        (_EVENT_SUMMARY_FIELDS, CalendarItem),
        (_EMAIL_SUMMARY_FIELDS, Message),
        (_EMAIL_FULL_FIELDS, Message),
        (_THREAD_CANDIDATE_FIELDS, Message),
    ],
)
def test_every_projected_field_name_exists_in_exchangelib(fields, item_type) -> None:
    """A typo in a projection constant would surface as ErrorInvalidPropertySet
    on a live server only -- the fakes in this suite never validate names."""
    known = {field.name for field in item_type.FIELDS}

    unknown = [name for name in fields if name not in known]

    assert unknown == [], f"unknown {item_type.__name__} fields: {unknown}"


@pytest.mark.parametrize(
    "item_type", [MeetingRequest, MeetingResponse, MeetingCancellation, MeetingMessage]
)
def test_meeting_items_in_a_mail_folder_know_the_recipient_flags(item_type) -> None:
    """Invitations share the inbox with messages but are not Message subclasses;
    projecting to_me/cc_me on a folder holding one must not break the listing."""
    known = {field.name for field in item_type.FIELDS}

    assert {"to_me", "cc_me"} <= known


def test_the_event_projection_excludes_the_body() -> None:
    """The body is the reason a week of a busy calendar used to be the heaviest
    response in the server; listings must not fetch it at all."""
    assert "body" not in _EVENT_SUMMARY_FIELDS
    assert "text_body" not in _EVENT_SUMMARY_FIELDS


def test_list_events_projects_the_query_and_omits_bodies(settings) -> None:
    folder = SimpleNamespace(
        id="cal-1",
        view=lambda start, end: _EventQuery([_event_item(body="agenda", text_body="agenda")]),
    )
    backend = _calendar_backend(settings, folder=folder)

    events = backend.list_events(
        ListEventsRequest(
            start=datetime(2026, 4, 13, 0, 0, tzinfo=UTC),
            end=datetime(2026, 4, 14, 0, 0, tzinfo=UTC),
        )
    )

    assert _EventQuery.projected == _EVENT_SUMMARY_FIELDS
    assert events[0].subject == "Sync"
    assert events[0].body is None


def test_get_event_still_returns_the_body(settings) -> None:
    backend = _calendar_backend(settings, item=_event_item(text_body="agenda"))

    event = backend.get_event(GetEventRequest(id="event-1"))

    assert event.body == "agenda"


# --- email summaries and headers ----------------------------------------------


def test_recipient_lists_live_on_the_full_email_not_the_summary() -> None:
    """A 50-row listing of a mailing-list folder would otherwise carry hundreds
    of {name, email} objects nobody asked for."""
    assert "to" not in EmailSummary.model_fields
    assert "to" in EmailFull.model_fields
    assert "to_recipients" not in _EMAIL_SUMMARY_FIELDS


def _mail_backend(settings, items):
    backend = EWSExchangeBackend(settings)
    fetches = []

    def fetch(**kwargs):
        fetches.append(kwargs)
        return iter(items)

    backend._account = SimpleNamespace(default_timezone=EWSTimeZone("UTC"), fetch=fetch)
    return backend, fetches


@pytest.mark.parametrize(
    "item_type", [MeetingRequest, MeetingResponse, MeetingCancellation, MeetingMessage]
)
def test_mail_fetch_supports_real_meeting_items(settings, item_type) -> None:
    meeting = item_type(id="meeting", subject="Planning", to_me=True, text_body="Agenda")
    backend, _ = _mail_backend(settings, [meeting])

    assert backend._fetch_item("meeting", expected_type=_MAIL_ITEM_TYPES) is meeting
    [email] = backend.get_emails(GetEmailsRequest(ids=["meeting"])).emails
    assert email.subject == "Planning"
    assert email.body_text == "Agenda"
    assert email.recipient_role == "to"


def test_get_emails_uses_one_batch_and_keeps_good_items_in_input_order(settings) -> None:
    items = [
        MeetingResponse(id="z", text_body="Yes"),
        ErrorItemNotFound("deleted"),
        CalendarItem(id="calendar"),
        Message(id="a", text_body="Hi"),
        Contact(id="contact"),
    ]
    backend, calls = _mail_backend(settings, items)
    ids = ["z", "deleted", "calendar", "a", "contact"]

    result = backend.get_emails(GetEmailsRequest(ids=ids))

    [call] = calls
    assert [item_id.id for item_id in call["ids"]] == ids
    assert [email.id for email in result.emails] == ["z", "a"]
    assert [(item.id, item.error) for item in result.failed] == [
        ("deleted", "not_found"),
        ("calendar", "not_found"),
        ("contact", "not_found"),
    ]


def test_get_emails_missing_response_is_not_found(settings) -> None:
    backend, _ = _mail_backend(settings, [])

    result = backend.get_emails(GetEmailsRequest(ids=["gone"]))

    assert result.emails == []
    assert [(item.id, item.error) for item in result.failed] == [("gone", "not_found")]


@pytest.mark.parametrize("include_extra", [False, True])
def test_get_emails_only_requests_html_and_headers_when_asked(settings, include_extra) -> None:
    mail = Message(
        id="msg",
        text_body="Body",
        body=HTMLBody("<p>Body</p>"),
        headers=[MessageHeader(name="X-Test", value="1")],
    )
    backend, calls = _mail_backend(settings, [mail])

    [email] = backend.get_emails(
        GetEmailsRequest(ids=["msg"], include_html=include_extra, include_headers=include_extra)
    ).emails

    [call] = calls
    assert ("headers" in call["only_fields"]) is include_extra
    assert ("body" in call["only_fields"]) is include_extra
    assert "unique_body" not in call["only_fields"]
    assert email.body_text == "Body"
    assert email.body_html == ("<p>Body</p>" if include_extra else None)
    assert email.headers == ({"X-Test": "1"} if include_extra else {})


def test_get_emails_converts_html_unique_body_and_truncates(settings) -> None:
    unique = HTMLBody(
        "<head><title>Hidden</title></head><style>.x {}</style><script>hidden</script>"
        "<div>Hello &amp; hi<br>Now</div><table><tr><td>First</td><td>Second</td></tr></table>"
        + "x"
        * 200
    )
    mail = Message(
        id="msg",
        text_body="quoted history",
        body=HTMLBody("<p>Quoted history</p>"),
        unique_body=unique,
    )
    backend, calls = _mail_backend(settings, [mail])

    [email] = backend.get_emails(
        GetEmailsRequest(ids=["msg"], unique_body=True, include_html=True, max_body_chars=100)
    ).emails

    assert "unique_body" in calls[0]["only_fields"]
    assert email.body_text == ("Hello & hi\nNow\nFirst Second\n" + "x" * 200)[:100]
    assert email.body_html == unique[:100]
    assert email.truncated


def test_get_emails_omits_outlook_comments_and_invisible_preheader_padding(settings) -> None:
    html = HTMLBody(
        "<style>template CSS</style><script>hidden script</script>"
        "<!-- template comment --><!--[if mso]><p>hidden Word text</p><![endif]-->"
        "<div>Просим учесть информацию.</div><div>&zwnj; &zwnj; &nbsp; &zwnj;</div>"
        "<p>1 декабря<br>20:00</p><table><tr><td>Первое<td>Второе</tr></table>"
        "<div>👩\u200d💻</div>"
    )
    backend, _ = _mail_backend(settings, [Message(id="msg", unique_body=html)])

    [email] = backend.get_emails(GetEmailsRequest(ids=["msg"], unique_body=True)).emails

    assert (
        email.body_text == "Просим учесть информацию.\n1 декабря\n20:00\nПервое Второе\n👩\u200d💻"
    )


def test_get_emails_uses_full_text_when_unique_body_is_missing(settings) -> None:
    mail = MeetingCancellation(id="msg", text_body="Cancelled")
    backend, _ = _mail_backend(settings, [mail])

    [email] = backend.get_emails(GetEmailsRequest(ids=["msg"], unique_body=True)).emails

    assert email.body_text == "Cancelled"
    assert email.body_html is None
    assert not email.truncated


def test_get_emails_uses_body_on_exchange_without_text_body(settings) -> None:
    mail = MeetingRequest(id="msg", body=HTMLBody("<p>Agenda</p>"))
    backend, calls = _mail_backend(settings, [mail])
    backend._account.version = Version(build=EXCHANGE_2010)

    [email] = backend.get_emails(GetEmailsRequest(ids=["msg"], unique_body=True)).emails

    assert "text_body" not in calls[0]["only_fields"]
    assert "body" in calls[0]["only_fields"]
    assert email.body_text == "Agenda"
    assert email.body_html is None


def test_get_emails_caps_total_text_and_html(settings) -> None:
    mail = Message(id="a", text_body="я" * 40_000, body=HTMLBody("<p>" + "я" * 40_000))
    later = MeetingMessage(id="b", text_body="ю" * 30_000)
    last = Message(id="c", text_body="Новый текст")
    backend, _ = _mail_backend(settings, [mail, later, last])

    first, second, third = backend.get_emails(
        GetEmailsRequest(ids=["a", "b", "c"], include_html=True, max_body_chars=60_000)
    ).emails

    assert len(first.body_text) == 40_000
    assert len(first.body_html) == 40_003
    assert not first.truncated
    assert len(second.body_text) == 19_997
    assert second.truncated
    assert third.body_text == ""
    assert third.truncated


# --- the two-phase thread fetch ------------------------------------------------


def _thin(item_id: str, hour: int) -> SimpleNamespace:
    return SimpleNamespace(
        id=item_id,
        subject="Hello",
        datetime_received=datetime(2026, 4, 7, hour, 0, tzinfo=UTC),
    )


def test_fetch_thread_bodies_refetches_everything_but_the_anchor(settings) -> None:
    anchor = _thin("email-anchor", 9)
    fetched_ids: list[list[str]] = []
    projections: list[list[str]] = []

    def fetch(ids, only_fields):
        fetched_ids.append([item_id.id for item_id in ids])
        projections.append(only_fields)
        return iter([SimpleNamespace(id=item_id.id, full=True) for item_id in ids])

    backend = EWSExchangeBackend(settings)
    backend._account = SimpleNamespace(fetch=fetch)

    result = backend._fetch_thread_bodies(
        [_thin("email-1", 8), anchor, _thin("email-2", 10)], anchor
    )

    assert fetched_ids == [["email-1", "email-2"]], "the anchor must not be refetched"
    # A bare GetItem would carry ~100 fields per message, MIME content included.
    [fields] = projections
    assert "unique_body" in fields
    assert not {"mime_content", "body", "headers"} & set(fields)
    assert result[1] is anchor
    assert [getattr(item, "full", False) for item in result] == [True, False, True]


def test_fetch_thread_bodies_drops_a_message_deleted_between_the_phases(settings) -> None:
    """ErrorItemNotFound for one id means that message genuinely no longer
    exists; the rest of the thread is still the right answer."""

    def fetch(ids, only_fields):
        return iter(
            [
                SimpleNamespace(id="email-1", full=True),
                ErrorItemNotFound("gone"),
            ]
        )

    backend = EWSExchangeBackend(settings)
    backend._account = SimpleNamespace(fetch=fetch)

    result = backend._fetch_thread_bodies([_thin("email-1", 8), _thin("email-2", 10)], anchor=None)

    assert [item.id for item in result] == ["email-1"]


def test_fetch_thread_bodies_surfaces_any_other_error(settings) -> None:
    def fetch(ids, only_fields):
        return iter([UnauthorizedError("bad creds")])

    backend = EWSExchangeBackend(settings)
    backend._account = SimpleNamespace(fetch=fetch)

    with pytest.raises(APIError) as excinfo:
        backend._fetch_thread_bodies([_thin("email-1", 8)], anchor=None)

    assert excinfo.value.code == "auth_failed"


def test_fetch_thread_bodies_skips_the_fetch_when_only_the_anchor_survived(settings) -> None:
    """A one-message thread already holds its body; a bulk fetch of zero ids
    would still cost an EWS round trip on some servers."""
    anchor = _thin("email-anchor", 9)
    backend = EWSExchangeBackend(settings)
    backend._account = SimpleNamespace()  # any fetch attempt would blow up here

    result = backend._fetch_thread_bodies([anchor], anchor)

    assert result == [anchor]
