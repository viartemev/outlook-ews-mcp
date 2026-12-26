from __future__ import annotations

import itertools
import json
import os
import threading
from datetime import UTC, datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace

import pytest
from exchangelib import CalendarItem, Message
from exchangelib.errors import (
    ErrorAccessDenied,
    ErrorInvalidIdEmpty,
    ErrorInvalidIdMalformed,
    ErrorIrresolvableConflict,
    ErrorItemNotFound,
    ErrorItemSavePropertyError,
    ErrorMailRecipientNotFound,
    ErrorNonExistentMailbox,
    ErrorServerBusy,
    ErrorTimeoutExpired,
    ErrorUnsupportedPathForQuery,
    RateLimitError,
    ResponseMessageError,
    TransportError,
    UnauthorizedError,
)
from exchangelib.ewsdatetime import EWSTimeZone
from exchangelib.folders import Calendar, Folder, Inbox, Root
from exchangelib.items import HARD_DELETE, MOVE_TO_DELETED_ITEMS, MeetingRequest
from exchangelib.properties import DistinguishedFolderId
from exchangelib.restriction import Q, Restriction
from exchangelib.services import FindFolder, GetFolder
from exchangelib.util import create_element, to_xml
from exchangelib.version import EXCHANGE_2016, Version

import outlook_mcp.exchange_client.base as exchange_client_base
import outlook_mcp.exchange_client.contacts as exchange_client_contacts
import outlook_mcp.exchange_client.email as exchange_client_email
from outlook_mcp.errors import APIError, AuthFailedError, NotFoundError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.models import (
    ActionResult,
    CreateFolderRequest,
    DeleteContactRequest,
    DeleteFolderRequest,
    FindFreeSlotsRequest,
    ForwardEmailRequest,
    GetContactRequest,
    RenameFolderRequest,
    ReplyEmailRequest,
    SearchContactsRequest,
    SearchEmailsRequest,
    SendResult,
)


@pytest.fixture(autouse=True)
def _configure_attachment_root(settings, tmp_path) -> None:
    settings.attachment_root = tmp_path


def _free_slots_request() -> FindFreeSlotsRequest:
    return FindFreeSlotsRequest.model_validate(
        {
            "attendees": ["user@example.com"],
            "duration": 60,
            "start": "2026-04-13T09:00:00+03:00",
            "end": "2026-04-13T11:00:00+03:00",
        }
    )


def _fake_account(views, captured: dict | None = None) -> SimpleNamespace:
    """An account answering get_free_busy_info with a generator, as exchangelib does."""

    def get_free_busy_info(**kwargs):
        if captured is not None:
            captured.update(kwargs)
        yield from views

    return SimpleNamespace(
        default_timezone=EWSTimeZone("Europe/Moscow"),
        protocol=SimpleNamespace(get_free_busy_info=get_free_busy_info),
    )


@pytest.mark.parametrize(
    ("configured", "expected"),
    [
        ("mail.example.com", "https://mail.example.com/EWS/Exchange.asmx"),
        ("https://mail.example.com", "https://mail.example.com/EWS/Exchange.asmx"),
        ("https://mail.example.com/", "https://mail.example.com/EWS/Exchange.asmx"),
        (
            "https://mail.example.com/EWS/Exchange.asmx",
            "https://mail.example.com/EWS/Exchange.asmx",
        ),
        (
            "https://mail.example.com/ews/exchange.asmx",
            "https://mail.example.com/ews/exchange.asmx",
        ),
        # A URL copied from a browser keeps its trailing slash. That used to miss
        # the suffix check and get a second "/EWS/Exchange.asmx" appended, leaving
        # a silently unreachable endpoint.
        (
            "https://mail.example.com/EWS/Exchange.asmx/",
            "https://mail.example.com/EWS/Exchange.asmx",
        ),
        (
            "  https://mail.example.com/EWS/Exchange.asmx  ",
            "https://mail.example.com/EWS/Exchange.asmx",
        ),
        ("http://mail.example.com", "http://mail.example.com/EWS/Exchange.asmx"),
    ],
)
def test_normalize_service_endpoint(settings, configured, expected) -> None:
    backend = EWSExchangeBackend(settings)

    assert backend._normalize_service_endpoint(configured) == expected


def test_normalize_service_endpoint_never_repeats_the_ews_path(settings) -> None:
    backend = EWSExchangeBackend(settings)

    for configured in (
        "mail.example.com",
        "https://mail.example.com/EWS/Exchange.asmx",
        "https://mail.example.com/EWS/Exchange.asmx/",
    ):
        assert backend._normalize_service_endpoint(configured).count("Exchange.asmx") == 1


def test_map_exception_classifies_by_exchangelib_type_not_message_text(settings) -> None:
    """Each of these must be matched by its actual exchangelib exception class, not
    by substring-matching the (English, server-supplied) exception message."""
    backend = EWSExchangeBackend(settings)

    conflict = backend._map_exception(ErrorIrresolvableConflict("conflict, retry"))
    assert conflict.code == "conflict"

    timeout = backend._map_exception(ErrorTimeoutExpired("the operation timed out"))
    assert timeout.code == "timeout"

    not_found = backend._map_exception(ErrorItemNotFound("no such item"), item_id="item-1")
    assert not_found.code == "not_found"
    assert not_found.extra["id"] == "item-1"

    # An invalid/read-only property in the save request is not a concurrent-edit
    # conflict and must not be reported as one.
    save_property = backend._map_exception(ErrorItemSavePropertyError("bad property"))
    assert save_property.code == "exchange_error"

    permission = backend._map_exception(ErrorAccessDenied("localized server message"))
    assert permission.code == "permission_denied"


def test_map_exception_marks_transient_busy_errors_as_retryable(settings) -> None:
    """These must be safe for ExchangeClient._retry_read to retry automatically on
    read-only calls -- the account's retry_policy is FailFast, so exchangelib no
    longer retries them internally (see exchange_client/base.py)."""
    backend = EWSExchangeBackend(settings)

    busy = backend._map_exception(ErrorServerBusy("server is busy"))
    assert busy.retryable is True

    timeout = backend._map_exception(ErrorTimeoutExpired("the operation timed out"))
    assert timeout.retryable is True

    rate_limited = backend._map_exception(RateLimitError("max timeout reached", wait=5))
    assert rate_limited.retryable is True


def test_map_exception_leaves_non_transient_errors_not_retryable(settings) -> None:
    backend = EWSExchangeBackend(settings)

    conflict = backend._map_exception(ErrorIrresolvableConflict("conflict, retry"))
    assert conflict.retryable is False

    not_found = backend._map_exception(ErrorItemNotFound("no such item"), item_id="item-1")
    assert not_found.retryable is False

    permission = backend._map_exception(ErrorAccessDenied("access denied"))
    assert permission.retryable is False


@pytest.mark.parametrize("error_cls", [ErrorInvalidIdMalformed, ErrorInvalidIdEmpty])
def test_map_exception_reports_a_malformed_id_as_an_input_error(settings, error_cls) -> None:
    """A truncated or retyped id can never succeed on retry; the caller has to fix
    the argument, and the message has to say how."""
    backend = EWSExchangeBackend(settings)

    mapped = backend._map_exception(error_cls("Id is malformed."), item_id="AAMkAD-truncated")

    assert mapped.code == "validation_error"
    assert "verbatim" in mapped.message
    assert mapped.extra["id"] == "AAMkAD-truncated"
    assert mapped.extra["exchange_code"] == error_cls.__name__
    assert mapped.retryable is False


def test_map_exception_reports_a_missing_mailbox_as_not_found(settings) -> None:
    backend = EWSExchangeBackend(settings)

    mapped = backend._map_exception(ErrorNonExistentMailbox("No mailbox with such guid"))

    assert mapped.code == "not_found"
    assert "mailbox" in mapped.message
    assert mapped.extra["exchange_code"] == "ErrorNonExistentMailbox"


def test_map_exception_names_the_ews_response_code_but_never_echoes_its_text(settings) -> None:
    """The generic "exchange rejected the request" gives a caller nothing to act on.
    exchangelib names one exception class per EWS ResponseCode, so the class name is
    the code -- safe to return, unlike the message, which can carry addresses."""
    backend = EWSExchangeBackend(settings)
    secret_detail = "mail.internal.example user@example.com"

    payload = backend._map_exception(ErrorMailRecipientNotFound(secret_detail)).to_dict()

    assert payload["error"] == "exchange_error"
    assert payload["exchange_code"] == "ErrorMailRecipientNotFound"
    assert secret_detail not in json.dumps(payload)


def test_map_exception_adds_no_exchange_code_without_an_ews_response_code(settings) -> None:
    backend = EWSExchangeBackend(settings)

    for exc in (TransportError("socket closed"), ResponseMessageError("no code")):
        assert "exchange_code" not in backend._map_exception(exc).to_dict()


def test_map_exception_does_not_log_raw_exchange_message(settings, caplog) -> None:
    backend = EWSExchangeBackend(settings)
    secret_detail = "mail.internal.example user@example.com"

    backend._map_exception(ErrorInvalidIdMalformed(secret_detail))

    assert secret_detail not in caplog.text


def test_find_free_slots_accepts_generator_response(settings) -> None:
    backend = EWSExchangeBackend(settings)
    captured: dict = {}
    backend._account = _fake_account([SimpleNamespace(merged="0" * 8)], captured)

    slots = backend.find_free_slots(_free_slots_request())

    assert captured["accounts"] == [("user@example.com", "Required", False)]
    assert captured["merged_free_busy_interval"] == 15
    assert len(slots) == 2
    assert slots[0].start.hour == 9
    assert slots[1].start.hour == 10


def test_find_free_slots_returns_empty_on_generator_without_views(settings) -> None:
    backend = EWSExchangeBackend(settings)
    backend._account = _fake_account([])

    assert backend.find_free_slots(_free_slots_request()) == []


def test_find_free_slots_raises_when_exchange_returns_error(settings) -> None:
    backend = EWSExchangeBackend(settings)
    backend._account = _fake_account([ErrorMailRecipientNotFound("No such recipient.")])

    with pytest.raises(APIError) as excinfo:
        backend.find_free_slots(_free_slots_request())

    assert excinfo.value.code == "exchange_error"
    assert excinfo.value.extra["exchange_code"] == "ErrorMailRecipientNotFound"


def test_find_free_slots_requires_every_attendee_free(settings) -> None:
    """A slot free for the first attendee but busy for a later one must not be reported."""
    backend = EWSExchangeBackend(settings)
    request = FindFreeSlotsRequest.model_validate(
        {
            "attendees": ["free@example.com", "busy@example.com"],
            "duration": 60,
            "start": "2026-04-13T09:00:00+03:00",
            "end": "2026-04-13T11:00:00+03:00",
        }
    )
    backend._account = _fake_account(
        [SimpleNamespace(merged="0" * 8), SimpleNamespace(merged="0000" + "2222")]
    )

    slots = backend.find_free_slots(request)

    assert len(slots) == 1
    assert slots[0].start.hour == 9


def test_find_free_slots_clamps_sub_5_minute_duration_to_ews_minimum(settings) -> None:
    """EWS rejects merged_free_busy_interval below 5, so a short meeting duration
    (e.g. 2 minutes) must still request a valid 5-minute sample, and slots must be
    matched against every sample the short slot overlaps."""
    backend = EWSExchangeBackend(settings)
    captured: dict = {}
    request = FindFreeSlotsRequest.model_validate(
        {
            "attendees": ["user@example.com"],
            "duration": 2,
            "start": "2026-04-13T09:00:00+03:00",
            "end": "2026-04-13T09:10:00+03:00",
        }
    )
    # Two 5-minute samples: first free ("0"), second busy ("1").
    backend._account = _fake_account([SimpleNamespace(merged="01")], captured)

    slots = backend.find_free_slots(request)

    assert captured["merged_free_busy_interval"] == 5
    # 9:04-9:06 would run into the busy 9:05-9:10 cell.
    assert [slot.start.minute for slot in slots] == [0, 2]


def test_find_free_slots_offers_a_slot_right_after_a_short_meeting(settings) -> None:
    """Candidates used to sit on a grid of `duration` anchored at `start`: after a
    9:00-9:30 meeting, a 60-minute search from 9:00 jumped straight to 10:00."""
    backend = EWSExchangeBackend(settings)
    # 9:00-9:30 busy, then free until 11:00.
    backend._account = _fake_account([SimpleNamespace(merged="22" + "000000")])

    slots = backend.find_free_slots(_free_slots_request())

    assert [(slot.start.hour, slot.start.minute) for slot in slots] == [(9, 30)]
    assert (slots[0].end.hour, slots[0].end.minute) == (10, 30)


def test_find_free_slots_offers_non_overlapping_slots(settings) -> None:
    backend = EWSExchangeBackend(settings)
    backend._account = _fake_account([SimpleNamespace(merged="0" * 8)])

    slots = backend.find_free_slots(_free_slots_request())

    assert all(a.end <= b.start for a, b in itertools.pairwise(slots))


def test_find_free_slots_treats_tentative_as_blocking(settings) -> None:
    backend = EWSExchangeBackend(settings)
    # Tentative 9:15-9:30 and 10:15-10:30: no free hour fits around them.
    backend._account = _fake_account([SimpleNamespace(merged="0100" + "0100")])

    assert backend.find_free_slots(_free_slots_request()) == []


def test_find_free_slots_reports_attendees_without_free_busy_data(settings) -> None:
    """NoData (an external address, no free/busy rights) used to count as busy, so
    a single such attendee made every search come back empty."""
    backend = EWSExchangeBackend(settings)
    request = FindFreeSlotsRequest.model_validate(
        {
            "attendees": ["me@example.com", "external@partner.example"],
            "duration": 60,
            "start": "2026-04-13T09:00:00+03:00",
            "end": "2026-04-13T11:00:00+03:00",
        }
    )
    backend._account = _fake_account(
        [SimpleNamespace(merged="0" * 8), SimpleNamespace(merged="5" * 8)]
    )

    slots = backend.find_free_slots(request)

    assert len(slots) == 2
    assert all(slot.all_available is False for slot in slots)
    assert all(slot.unknown_attendees == ["external@partner.example"] for slot in slots)


def test_find_free_slots_filters_by_work_hours(settings) -> None:
    backend = EWSExchangeBackend(settings)
    request = FindFreeSlotsRequest.model_validate(
        {
            "attendees": ["user@example.com"],
            "duration": 60,
            "start": "2026-04-13T08:00:00+03:00",
            "end": "2026-04-13T11:00:00+03:00",
            "work_hours": {"start": "09:00", "end": "18:00"},
        }
    )
    backend._account = _fake_account([SimpleNamespace(merged="0" * 12)])

    slots = backend.find_free_slots(request)

    assert len(slots) == 2
    assert slots[0].start.hour == 9
    assert slots[1].start.hour == 10


def test_find_free_slots_sends_window_in_utc(settings) -> None:
    """An on-prem Exchange 2019 server was observed to shift MergedFreeBusy by
    (request offset - server offset) when the TimeWindow carries a numeric offset;
    with UTC (``Z``) the grid starts at StartTime. The absolute window must stay
    the requested one."""
    backend = EWSExchangeBackend(settings)
    captured: dict = {}
    backend._account = _fake_account([SimpleNamespace(merged="00")], captured)

    backend.find_free_slots(_free_slots_request())

    assert captured["start"].tzinfo.key == "UTC"
    assert captured["end"].tzinfo.key == "UTC"
    assert captured["start"] == datetime(2026, 4, 13, 6, 0, tzinfo=UTC)
    assert captured["end"] == datetime(2026, 4, 13, 8, 0, tzinfo=UTC)


def test_find_free_slots_returns_slots_in_mailbox_timezone(settings) -> None:
    backend = EWSExchangeBackend(settings)
    # First hour busy, second free: the free cell is counted from the requested start.
    backend._account = _fake_account([SimpleNamespace(merged="2222" + "0000")])

    slots = backend.find_free_slots(_free_slots_request())

    moscow = timezone(timedelta(hours=3))
    assert [(slot.start, slot.end) for slot in slots] == [
        (datetime(2026, 4, 13, 10, 0, tzinfo=moscow), datetime(2026, 4, 13, 11, 0, tzinfo=moscow))
    ]
    assert slots[0].start.utcoffset() == timedelta(hours=3)


def test_fetch_item_raises_api_error_when_exchange_returns_error(settings) -> None:
    backend = EWSExchangeBackend(settings)

    def fetch(ids, folder=None):
        yield ErrorInvalidIdMalformed("Id is malformed.")

    backend._account = SimpleNamespace(fetch=fetch)

    with pytest.raises(APIError) as excinfo:
        backend._fetch_item("not-an-ews-id")

    assert excinfo.value.code == "validation_error"
    assert excinfo.value.extra["id"] == "not-an-ews-id"


def test_fetch_item_rejects_item_whose_parent_folder_does_not_match_requested_folder(
    settings,
) -> None:
    """Account.fetch(folder=...) only uses `folder` to validate `only_fields` against
    that folder's allowed fields -- it does NOT restrict which item an id resolves to.
    Passing a calendar_id/folder as a scoping argument must not let an id belonging to
    a different folder (e.g. a different calendar, or a personal contact when a GAL
    lookup was intended) be fetched and acted on as if it lived in the requested one."""
    backend = EWSExchangeBackend(settings)
    item = SimpleNamespace(id="item-1", parent_folder_id=SimpleNamespace(id="folder-other"))
    backend._account = SimpleNamespace(fetch=lambda **kwargs: iter([item]))
    requested_folder = SimpleNamespace(id="folder-requested")

    with pytest.raises(NotFoundError):
        backend._fetch_item("item-1", folder=requested_folder)


def test_fetch_item_accepts_item_whose_parent_folder_matches_requested_folder(settings) -> None:
    backend = EWSExchangeBackend(settings)
    item = SimpleNamespace(id="item-1", parent_folder_id=SimpleNamespace(id="folder-1"))
    backend._account = SimpleNamespace(fetch=lambda **kwargs: iter([item]))
    requested_folder = SimpleNamespace(id="folder-1")

    assert backend._fetch_item("item-1", folder=requested_folder) is item


def test_fetch_item_rejects_item_with_no_resolvable_parent_folder_when_scoped(settings) -> None:
    """A missing parent_folder_id (or an unresolved folder id on the requested folder)
    must fail closed rather than silently skipping the scoping check."""
    backend = EWSExchangeBackend(settings)
    item = SimpleNamespace(id="item-1", parent_folder_id=None)
    backend._account = SimpleNamespace(fetch=lambda **kwargs: iter([item]))
    requested_folder = SimpleNamespace(id="folder-1")

    with pytest.raises(NotFoundError):
        backend._fetch_item("item-1", folder=requested_folder)


def test_fetch_item_rejects_wrong_item_type(settings) -> None:
    backend = EWSExchangeBackend(settings)
    event = CalendarItem(id="event-1")
    backend._account = SimpleNamespace(fetch=lambda **kwargs: iter([event]))

    with pytest.raises(APIError) as excinfo:
        backend._fetch_item("event-1", expected_type=Message)

    assert excinfo.value.code == "not_found"


def test_get_contact_reads_notes_from_body_not_readonly_notes_field(settings) -> None:
    """Regression test: Contact.notes is read-only in exchangelib, so reading it
    always returned None. Outlook stores contact notes in the item body."""
    backend = EWSExchangeBackend(settings)
    item = SimpleNamespace(
        id="contact-1",
        display_name="Ivan Ivanov",
        file_as=None,
        given_name=None,
        surname=None,
        email_addresses=[],
        phone_numbers=[],
        physical_addresses=[],
        company_name=None,
        job_title=None,
        department=None,
        manager=None,
        birthday=None,
        text_body="Met at the conference",
        parent_folder_id=SimpleNamespace(id="contacts-1"),
    )
    backend._account = SimpleNamespace(
        fetch=lambda **kwargs: iter([item]), contacts=SimpleNamespace(id="contacts-1")
    )

    contact = backend.get_contact(GetContactRequest(id="contact-1"))

    assert contact.notes == "Met at the conference"


def test_get_contact_rejects_item_that_actually_lives_in_a_different_folder(settings) -> None:
    """Regression: an id resolving to an item outside the personal Contacts folder
    (e.g. moved to another folder, or belonging to a different item type entirely)
    must not be returned as if it were a contact in Contacts -- Account.fetch(folder=...)
    doesn't enforce that on its own."""
    backend = EWSExchangeBackend(settings)
    item = SimpleNamespace(id="contact-1", parent_folder_id=SimpleNamespace(id="some-other-folder"))
    backend._account = SimpleNamespace(
        fetch=lambda **kwargs: iter([item]), contacts=SimpleNamespace(id="contacts-1")
    )

    with pytest.raises(APIError) as excinfo:
        backend.get_contact(GetContactRequest(id="contact-1"))
    assert excinfo.value.code == "not_found"


def test_get_contact_resolves_gal_address(settings, monkeypatch) -> None:
    backend = EWSExchangeBackend(settings)
    captured: dict = {}
    gal_contact = SimpleNamespace(
        id=None,
        display_name="Ivan Ivanov",
        file_as=None,
        given_name="Ivan",
        surname="Ivanov",
        email_addresses=[
            SimpleNamespace(
                label="EmailAddress1",
                email="X500:/o=ORG/ou=Exchange Administrative Group/cn=ivan",
            ),
            SimpleNamespace(label="EmailAddress2", email="SMTP:ivan@example.com"),
        ],
        phone_numbers=[SimpleNamespace(label="BusinessPhone", phone_number="+79990000000")],
        physical_addresses=[],
        company_name="Example",
        job_title="Manager",
        department="Sales",
        manager=None,
        notes=None,
        birthday=None,
    )

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            captured.update(kwargs)
            yield SimpleNamespace(email_address="ivan@example.com", name="Ivan Ivanov"), gal_contact

    def fetch(ids, folder=None):
        raise AssertionError("GAL contacts must not be fetched from the personal contacts folder")

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(fetch=fetch, contacts=object(), protocol=object())

    contact = backend.get_contact(GetContactRequest(id="ivan@example.com"))

    assert captured["unresolved_entries"] == ["ivan@example.com"]
    assert contact.source == "gal"
    assert contact.id == "ivan@example.com"
    assert contact.display_name == "Ivan Ivanov"
    assert [entry.address for entry in contact.email_addresses] == ["ivan@example.com"]
    assert [entry.number for entry in contact.phone_numbers] == ["+79990000000"]
    assert contact.job_title == "Manager"


def test_get_contact_keeps_only_smtp_addresses_of_gal_contact(settings, monkeypatch) -> None:
    """The GAL returns X500 proxy addresses that are not valid SMTP addresses."""
    backend = EWSExchangeBackend(settings)
    gal_contact = SimpleNamespace(
        display_name="Ivan Ivanov",
        file_as=None,
        email_addresses=[
            SimpleNamespace(
                label="EmailAddress1",
                email="X500:/o=TANDER/ou=Exchange Administrative Group/cn=ivan",
            ),
            SimpleNamespace(label="EmailAddress2", email="SMTP:ivan.alias@example.com"),
        ],
        phone_numbers=[SimpleNamespace(label="BusinessPhone", phone_number=None)],
        physical_addresses=[],
    )

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            yield SimpleNamespace(email_address="ivan@example.com", name="Ivan Ivanov"), gal_contact

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(contacts=object(), protocol=object())

    contact = backend.get_contact(GetContactRequest(id="ivan@example.com"))

    assert [entry.address for entry in contact.email_addresses] == [
        "ivan@example.com",
        "ivan.alias@example.com",
    ]
    assert contact.phone_numbers == []


def test_get_contact_raises_not_found_when_gal_has_no_match(settings, monkeypatch) -> None:
    backend = EWSExchangeBackend(settings)

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            return iter(())

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(contacts=object(), protocol=object())

    with pytest.raises(APIError) as excinfo:
        backend.get_contact(GetContactRequest(id="nobody@example.com"))

    assert excinfo.value.code == "not_found"


def test_search_contacts_matches_personal_contact_by_email_not_just_display_name(
    settings, monkeypatch
) -> None:
    """Regression guard: search_contacts used to filter personal contacts on
    display_name only, so a query matching only the email/company/job_title
    found nothing."""
    backend = EWSExchangeBackend(settings)
    matched_contact = SimpleNamespace(
        id="contact-1",
        display_name="Ivan Ivanov",
        file_as=None,
        email_addresses=[SimpleNamespace(email="ivan@example.com")],
        phone_numbers=[],
        company_name="Acme",
        job_title="Manager",
        department=None,
    )
    captured: dict = {}

    class FakeQuerySet(list):
        def only(self, *fields):
            return self

    class FakeContactsFolder:
        def filter(self, restriction):
            captured["restriction"] = restriction
            return FakeQuerySet([matched_contact])

    backend._account = SimpleNamespace(contacts=FakeContactsFolder(), protocol=object())

    results = backend.search_contacts(
        SearchContactsRequest(query="ivan@example.com", source="personal")
    )

    assert [r.id for r in results] == ["contact-1"]
    # The filter must actually search more than display_name.
    assert "email_addresses" in str(captured["restriction"])


def test_search_contacts_propagates_resolve_names_error_instead_of_unpacking_it(
    settings, monkeypatch
) -> None:
    """Regression guard: an Exception entry yielded by ResolveNames used to be
    unpacked directly as `(mailbox, contact)`, which raises a confusing
    unpacking TypeError instead of the mapped APIError."""
    backend = EWSExchangeBackend(settings)

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            yield UnauthorizedError("access denied")

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(contacts=object(), protocol=object())

    with pytest.raises(AuthFailedError):
        backend.search_contacts(SearchContactsRequest(query="ivan", source="gal"))


def test_search_contacts_gal_result_id_is_resolvable_by_get_contact(settings, monkeypatch) -> None:
    """Regression guard: search_contacts(source="gal") used to return the GAL
    contact's opaque contact.id, which get_contact() cannot resolve (its "@"
    heuristic routes it to the personal contacts folder instead of the GAL).
    The id search_contacts hands back must be the SMTP address so the two
    calls round-trip."""
    backend = EWSExchangeBackend(settings)
    gal_contact = SimpleNamespace(
        id="AAA=opaque-ad-object-id",
        display_name="Ivan Ivanov",
        file_as=None,
        email_addresses=[
            SimpleNamespace(
                label="EmailAddress1",
                email="X500:/o=ORG/ou=Exchange Administrative Group/cn=ivan",
            ),
            SimpleNamespace(label="EmailAddress2", email="SMTP:ivan@example.com"),
        ],
        phone_numbers=[],
        company_name=None,
        job_title=None,
        department=None,
    )

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            yield SimpleNamespace(email_address="ivan@example.com", name="Ivan Ivanov"), gal_contact

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(contacts=object(), protocol=object())

    results = backend.search_contacts(SearchContactsRequest(query="ivan", source="gal"))

    assert len(results) == 1
    assert results[0].id == "ivan@example.com"
    assert results[0].email_addresses == ["ivan@example.com"]

    def fetch(ids, folder=None):
        raise AssertionError("GAL contacts must not be fetched from the personal contacts folder")

    backend._account = SimpleNamespace(fetch=fetch, contacts=object(), protocol=object())
    contact = backend.get_contact(GetContactRequest(id=results[0].id))

    assert contact.source == "gal"
    assert contact.display_name == "Ivan Ivanov"


def test_search_contacts_skips_gal_result_without_smtp_address(settings, monkeypatch) -> None:
    backend = EWSExchangeBackend(settings)
    gal_contact = SimpleNamespace(
        id="AAA=opaque-ad-object-id",
        display_name="Legacy Recipient",
        file_as=None,
        email_addresses=[
            SimpleNamespace(
                label="EmailAddress1",
                email="X500:/o=ORG/ou=Exchange Administrative Group/cn=legacy",
            )
        ],
        phone_numbers=[],
        company_name=None,
        job_title=None,
        department=None,
    )

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            yield SimpleNamespace(email_address="/o=ORG/ou=legacy"), gal_contact

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(contacts=object(), protocol=object())

    assert backend.search_contacts(SearchContactsRequest(query="legacy", source="gal")) == []


def test_get_contact_explicit_source_bypasses_at_sign_heuristic(settings, monkeypatch) -> None:
    """A legacy Exchange DN (no "@") passed with an explicit source="gal" must
    be resolved against the GAL instead of being misrouted to the personal
    contacts folder by the "@"-based heuristic."""
    backend = EWSExchangeBackend(settings)
    legacy_dn = "/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=ivan"
    gal_contact = SimpleNamespace(
        id=None,
        display_name="Ivan Ivanov",
        file_as=None,
        email_addresses=[SimpleNamespace(label="EmailAddress1", email="ivan@example.com")],
        phone_numbers=[],
        company_name=None,
        job_title=None,
        department=None,
        physical_addresses=[],
        manager=None,
        notes=None,
        birthday=None,
    )

    class FakeResolveNames:
        def __init__(self, protocol) -> None:
            self.protocol = protocol

        def call(self, **kwargs):
            yield SimpleNamespace(email_address="ivan@example.com", name="Ivan Ivanov"), gal_contact

    def fetch(ids, folder=None):
        raise AssertionError(
            "Legacy DN with source='gal' must not hit the personal contacts folder"
        )

    monkeypatch.setattr(exchange_client_contacts, "ResolveNames", FakeResolveNames)
    backend._account = SimpleNamespace(fetch=fetch, contacts=object(), protocol=object())

    contact = backend.get_contact(GetContactRequest(id=legacy_dn, source="gal"))

    assert contact.source == "gal"
    assert contact.display_name == "Ivan Ivanov"


def test_delete_contact_soft_deletes_by_default(settings) -> None:
    backend = EWSExchangeBackend(settings)
    contacts_folder = SimpleNamespace(id="contacts-folder")
    calls: list[str] = []
    contact = SimpleNamespace(
        id="contact-1",
        parent_folder_id=SimpleNamespace(id="contacts-folder"),
        move_to_trash=lambda: calls.append("move_to_trash"),
        delete=lambda: calls.append("delete"),
    )
    backend._account = SimpleNamespace(
        fetch=lambda **kwargs: iter([contact]), contacts=contacts_folder
    )

    result = backend.delete_contact(DeleteContactRequest(id="contact-1"))

    assert calls == ["move_to_trash"]
    assert result.status == "deleted"


def test_delete_contact_hard_delete_bypasses_trash(settings) -> None:
    """Checks the hard_delete option so callers can permanently
    remove a contact instead of just moving it to Deleted Items."""
    backend = EWSExchangeBackend(settings)
    contacts_folder = SimpleNamespace(id="contacts-folder")
    calls: list[str] = []
    contact = SimpleNamespace(
        id="contact-1",
        parent_folder_id=SimpleNamespace(id="contacts-folder"),
        move_to_trash=lambda: calls.append("move_to_trash"),
        delete=lambda: calls.append("delete"),
    )
    backend._account = SimpleNamespace(
        fetch=lambda **kwargs: iter([contact]), contacts=contacts_folder
    )

    result = backend.delete_contact(DeleteContactRequest(id="contact-1", hard_delete=True))

    assert calls == ["delete"]
    assert result.status == "deleted"


def _fake_account_for_folder_resolution(root) -> SimpleNamespace:
    return SimpleNamespace(
        root=root,
        inbox=object(),
        sent=object(),
        drafts=object(),
        trash=object(),
        junk=object(),
        calendar=object(),
        contacts=object(),
    )


def test_resolve_archive_keyword_prefers_named_folder_under_tois(settings) -> None:
    # "archive" should resolve to the user's named Archive folder under Top of
    # Information Store, not the separate personal-archive mailbox.
    archive_folder = SimpleNamespace(id="archive-1", name="Archive", children=[])
    tois = SimpleNamespace(children=[archive_folder])
    root = SimpleNamespace(children=[tois], tois=tois)

    class Account(SimpleNamespace):
        @property
        def archive_root(self):
            raise AssertionError("must not touch personal-archive mailbox when named folder exists")

    backend = EWSExchangeBackend(settings)
    backend._account = Account(
        root=root,
        tois=tois,
        inbox=object(),
        sent=object(),
        drafts=object(),
        trash=object(),
        junk=object(),
        calendar=object(),
        contacts=object(),
    )

    assert backend._resolve_folder("archive") is archive_folder


def test_resolve_archive_keyword_falls_back_to_archive_mailbox_when_no_named_folder(
    settings,
) -> None:
    # When no named "Archive" folder exists, fall back to the personal-archive mailbox.
    archive_mailbox = SimpleNamespace(id="archive-mailbox", name="Archive")
    root = SimpleNamespace(children=[])

    class Account(SimpleNamespace):
        archive_root = archive_mailbox

    backend = EWSExchangeBackend(settings)
    backend._account = Account(
        root=root,
        inbox=object(),
        sent=object(),
        drafts=object(),
        trash=object(),
        junk=object(),
        calendar=object(),
        contacts=object(),
    )

    assert backend._resolve_folder("archive") is archive_mailbox


@pytest.fixture
def folder_account():
    version = Version(build=EXCHANGE_2016)
    account = SimpleNamespace(
        version=version,
        protocol=SimpleNamespace(version=version),
        locale="en_US",
        primary_smtp_address="user@example.com",
    )
    account.root = Root(account=account)
    return account


def _folder_response(folder_id, name, folder_class="IPF.Note"):
    return to_xml(
        (
            '<t:Folders xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">'
            f'<t:Folder><t:FolderId Id="{folder_id}" ChangeKey="ck"/>'
            f"<t:FolderClass>{folder_class}</t:FolderClass>"
            f"<t:DisplayName>{name}</t:DisplayName></t:Folder></t:Folders>"
        ).encode()
    ).getroot()


def test_resolve_folder_by_id_uses_targeted_lookup_not_full_walk(
    settings, monkeypatch, folder_account
) -> None:
    backend = EWSExchangeBackend(settings)
    backend._account = folder_account
    requested = []

    # Keep exchangelib's response parser in the loop. It needs the requested
    # folder's root to attach the result to the correct account.
    def get_folders(self, payload_func, items, **kwargs):
        requested.extend(folder.id for folder in items)
        yield from _folder_response("AAA=", "Projects")

    monkeypatch.setattr(GetFolder, "_chunked_get_elements", get_folders)
    monkeypatch.setattr(backend, "_find_folder_by_path", lambda *_: None)
    result = backend._resolve_folder("AAA=")

    assert requested == ["AAA="]
    assert result.account is folder_account
    assert (result.id, result.name, result.changekey) == ("AAA=", "Projects", "ck")


@pytest.fixture
def shared_folder_backend(settings, monkeypatch, folder_account):
    class Delegate(SimpleNamespace):
        @property
        def root(self):
            raise ErrorAccessDenied("root not shared")

        @property
        def inbox(self):
            return self.root.get_default_folder(Inbox)

    backend = EWSExchangeBackend(settings)
    account = Delegate(**vars(folder_account))
    backend._account = account
    requested = []

    def get_folders(self, payload_func, items, **kwargs):
        requested.extend(f.id for f in items)
        yield from _folder_response("AAA=/BBB==", "Sub")

    def find_pages(self, payload_func, kwargs, expected_message_count):
        [start] = kwargs["folders"]
        # The real pager has already keyed its state by this folder.
        original_hash = hash(start)
        payload = payload_func(**kwargs)
        assert hash(start) == original_hash
        match = payload.find(".//{*}Contains")
        assert match is not None
        assert match.get("ContainmentMode") == "FullString"
        assert match.get("ContainmentComparison") == "IgnoreCase"
        name = match.find("{*}Constant").get("Value")
        requested.append((start.to_id().id, payload.get("Traversal"), name))
        if start.id == "AAA=/BBB==":
            return [(None, None)]
        page = create_element("m:RootFolder")
        page.append(_folder_response("AAA=/BBB==", "Sub"))
        return [(page, None)]

    monkeypatch.setattr(GetFolder, "_chunked_get_elements", get_folders)
    monkeypatch.setattr(FindFolder, "_get_pages", find_pages)
    return backend, requested


def test_shared_folder_by_id_and_path_with_no_root_access(shared_folder_backend) -> None:
    backend, requested = shared_folder_backend
    account = backend.account
    by_id = backend._resolve_folder("AAA=/BBB==")
    assert by_id.account is account
    assert by_id.name == "Sub"
    assert requested == ["AAA=/BBB=="]
    by_path = backend._resolve_folder("inbox/sub")
    assert by_path.id == by_id.id
    assert by_path.name == "Sub"
    assert by_path.account is account
    assert requested == ["AAA=/BBB==", ("inbox", "Shallow", "sub")]
    with pytest.raises(NotFoundError):
        backend._resolve_folder("Inbox/Sub/Missing")
    assert requested[-1] == ("AAA=/BBB==", "Shallow", "Missing")
    with pytest.raises(APIError) as excinfo:
        backend.delete_folder(DeleteFolderRequest(folder="AAA=/BBB=="))
    assert excinfo.value.code == "permission_denied"


@pytest.mark.parametrize("parent", ["AAA=/BBB==", "Inbox/Sub"])
def test_create_folder_requires_hierarchy_before_save(
    shared_folder_backend, monkeypatch, parent
) -> None:
    backend, requested = shared_folder_backend

    def unexpected_save(self):
        pytest.fail("save can write to Exchange before updating the folder cache")

    monkeypatch.setattr(Folder, "save", unexpected_save)
    with pytest.raises(APIError) as excinfo:
        backend.create_folder(CreateFolderRequest(parent=parent, name="Child"))
    assert excinfo.value.code == "permission_denied"
    assert len(requested) == 1


def test_resolve_folder_by_id_containing_slash_is_not_treated_as_path(
    settings, monkeypatch
) -> None:
    backend = EWSExchangeBackend(settings)
    resolved_folder = SimpleNamespace(id="AAA=/BBB==", name="Projects")
    captured: dict = {}

    class FakeFolderCollection:
        def __init__(self, account, folders) -> None:
            captured["folders"] = folders

        def resolve(self):
            yield resolved_folder

    class PoisonRoot:
        children: list = []

        def walk(self):
            raise AssertionError("must not walk the full folder tree to resolve by id")

        def clear_cache(self):
            raise AssertionError("must not reload the folder tree when the id resolves")

    monkeypatch.setattr(exchange_client_base, "FolderCollection", FakeFolderCollection)
    backend._account = _fake_account_for_folder_resolution(PoisonRoot())

    result = backend._resolve_folder("AAA=/BBB==")

    assert result is resolved_folder
    assert captured["folders"][0].id == "AAA=/BBB=="


def test_resolve_folder_falls_back_to_name_lookup_when_id_lookup_is_empty(
    settings, monkeypatch
) -> None:
    backend = EWSExchangeBackend(settings)
    child = SimpleNamespace(name="Projects")

    class FakeFolderCollection:
        def __init__(self, account, folders) -> None:
            pass

        def resolve(self):
            return iter(())

    monkeypatch.setattr(exchange_client_base, "FolderCollection", FakeFolderCollection)
    backend._account = _fake_account_for_folder_resolution(SimpleNamespace(children=[child]))

    result = backend._resolve_folder("Projects")

    assert result is child


def test_resolve_folder_falls_back_to_name_lookup_when_id_lookup_errors(
    settings, monkeypatch
) -> None:
    backend = EWSExchangeBackend(settings)
    child = SimpleNamespace(name="Projects")

    class FakeFolderCollection:
        def __init__(self, account, folders) -> None:
            pass

        def resolve(self):
            raise ErrorInvalidIdMalformed("Id is malformed.")

    monkeypatch.setattr(exchange_client_base, "FolderCollection", FakeFolderCollection)
    backend._account = _fake_account_for_folder_resolution(SimpleNamespace(children=[child]))

    result = backend._resolve_folder("Projects")

    assert result is child


class _EmptyIdLookup:
    def __init__(self, account, folders) -> None:
        pass

    def resolve(self):
        return iter(())


def test_resolve_folder_finds_user_folders_under_top_of_information_store(
    settings, monkeypatch
) -> None:
    """A real mailbox keeps user folders under Top of Information Store; root's
    own children are TOIS plus dozens of hidden system folders. Verified against
    a live Exchange 2019 mailbox where every user folder failed to resolve."""
    backend = EWSExchangeBackend(settings)
    projects = SimpleNamespace(name="Help Заявки", children=[])
    tois = SimpleNamespace(name="Top of Information Store", children=[projects])
    root = SimpleNamespace(name="root", children=[tois], tois=tois)

    monkeypatch.setattr(exchange_client_base, "FolderCollection", _EmptyIdLookup)
    backend._account = _fake_account_for_folder_resolution(root)

    assert backend._resolve_folder("Help Заявки") is projects
    # Case-insensitive, like every other name comparison in this resolver.
    assert backend._resolve_folder("help заявки") is projects


def test_resolve_folder_walks_a_path_rooted_at_a_wellknown_folder(settings, monkeypatch) -> None:
    backend = EWSExchangeBackend(settings)
    clients = SimpleNamespace(name="Clients", children=[])
    projects = SimpleNamespace(name="Projects", children=[clients])
    inbox = SimpleNamespace(name="Входящие", children=[projects])
    tois = SimpleNamespace(name="Top of Information Store", children=[inbox])
    root = SimpleNamespace(name="root", children=[tois], tois=tois)

    monkeypatch.setattr(exchange_client_base, "FolderCollection", _EmptyIdLookup)
    account = _fake_account_for_folder_resolution(root)
    account.inbox = inbox
    backend._account = account

    assert backend._resolve_folder("Inbox/Projects/Clients") is clients


def test_resolve_folder_survives_a_mailbox_without_tois(settings, monkeypatch) -> None:
    backend = EWSExchangeBackend(settings)
    child = SimpleNamespace(name="Projects", children=[])

    class RootWithoutTois(SimpleNamespace):
        @property
        def tois(self):
            raise ErrorItemNotFound("no TOIS on this mailbox")

    root = RootWithoutTois(name="root", children=[child])
    monkeypatch.setattr(exchange_client_base, "FolderCollection", _EmptyIdLookup)
    backend._account = _fake_account_for_folder_resolution(root)

    assert backend._resolve_folder("Projects") is child


def test_resolve_folder_raises_not_found_for_an_unknown_path(settings, monkeypatch) -> None:
    backend = EWSExchangeBackend(settings)
    tois = SimpleNamespace(name="Top of Information Store", children=[])
    root = SimpleNamespace(name="root", children=[tois], tois=tois, clear_cache=lambda: None)

    monkeypatch.setattr(exchange_client_base, "FolderCollection", _EmptyIdLookup)
    backend._account = _fake_account_for_folder_resolution(root)

    with pytest.raises(NotFoundError):
        backend._resolve_folder("Nope/Nowhere")


def test_resolve_folder_by_id_propagates_auth_failure_instead_of_swallowing_it(
    settings, monkeypatch
) -> None:
    """Regression guard: an auth/network failure while resolving a folder id must
    surface as AuthFailedError, not be treated the same as 'not an id' and
    silently fall through to a path lookup that can only ever misreport
    not_found."""
    backend = EWSExchangeBackend(settings)

    class FakeFolderCollection:
        def __init__(self, account, folders) -> None:
            pass

        def resolve(self):
            raise UnauthorizedError("access denied")

    class PoisonRoot:
        children: list = []

        def clear_cache(self):
            raise AssertionError("must not retry the path lookup after a real auth failure")

    monkeypatch.setattr(exchange_client_base, "FolderCollection", FakeFolderCollection)
    backend._account = _fake_account_for_folder_resolution(PoisonRoot())

    with pytest.raises(AuthFailedError):
        backend._resolve_folder("AAA=")


def test_resolve_folder_archive_propagates_auth_failure_instead_of_falling_back_to_root(
    settings,
) -> None:
    root = SimpleNamespace()

    class NoArchiveAccount(SimpleNamespace):
        @property
        def archive_root(self):
            raise UnauthorizedError("access denied")

    backend = EWSExchangeBackend(settings)
    backend._account = NoArchiveAccount(
        root=root,
        inbox=object(),
        sent=object(),
        drafts=object(),
        trash=object(),
        junk=object(),
        calendar=object(),
        contacts=object(),
    )

    with pytest.raises(AuthFailedError):
        backend._resolve_folder("archive")


def test_reply_email_sends_response_object_when_no_attachments(settings) -> None:
    backend = EWSExchangeBackend(settings)
    events: list[tuple] = []

    class FakeResponse:
        def send(self):
            events.append(("send",))

    class FakeItem:
        subject = "Hello"

        def create_reply(self, subject, body):
            events.append(("create_reply", subject, body))
            return FakeResponse()

    def fetch(ids, folder=None):
        yield FakeItem()

    backend._account = SimpleNamespace(fetch=fetch)

    result = backend.reply_email(ReplyEmailRequest(id="msg-1", body="Reply body"))

    assert events == [("create_reply", "Re: Hello", "Reply body"), ("send",)]
    assert result == SendResult(id=None, status="submitted")


def test_reply_email_saves_draft_attaches_files_then_sends(settings, tmp_path) -> None:
    backend = EWSExchangeBackend(settings)
    attachment_path = tmp_path / "note.txt"
    attachment_path.write_text("hi")
    events: list[tuple] = []
    drafts_folder = SimpleNamespace(id="drafts-folder")
    sent_folder = SimpleNamespace(id="sent-folder")

    class FakeMessage:
        id = "sent-1"
        parent_folder_id = SimpleNamespace(id="drafts-folder")

        def attach(self, attachment):
            events.append(("attach", attachment.name))

        def send(self, copy_to_folder):
            assert copy_to_folder is sent_folder
            events.append(("send",))

    class FakeDraft:
        id = "draft-1"

    class FakeResponse:
        def save(self, folder):
            events.append(("save", folder))
            return FakeDraft()

    class FakeItem:
        subject = "Hello"

        def create_reply_all(self, subject, body):
            events.append(("create_reply_all", subject, body))
            return FakeResponse()

    fetch_results = iter([FakeItem(), FakeMessage()])

    def fetch(ids, folder=None):
        yield next(fetch_results)

    backend._account = SimpleNamespace(fetch=fetch, drafts=drafts_folder, sent=sent_folder)

    result = backend.reply_email(
        ReplyEmailRequest(
            id="msg-1", body="Reply body", reply_all=True, attachments=[attachment_path]
        )
    )

    assert events == [
        ("create_reply_all", "Re: Hello", "Reply body"),
        ("save", drafts_folder),
        ("attach", "note.txt"),
        ("send",),
    ]
    assert result == SendResult(id=None, status="submitted")


@pytest.mark.parametrize(
    ("original", "expected"),
    [
        ("Hello", "Re: Hello"),
        # Replying inside a thread must not stack markers: a few rounds of
        # "Re: Re: Re: " and the subject is unreadable.
        ("Re: Hello", "Re: Hello"),
        ("RE: Hello", "RE: Hello"),
        ("Re[2]: Hello", "Re[2]: Hello"),
        ("Ответ: Привет", "Ответ: Привет"),
        # A forward marker is not a reply marker -- Outlook sends "RE: FW: ...".
        ("FW: Hello", "Re: FW: Hello"),
        ("", "Re:"),
    ],
)
def test_reply_email_does_not_stack_reply_prefixes(settings, original, expected) -> None:
    backend = EWSExchangeBackend(settings)
    captured: list[str] = []

    class FakeResponse:
        def send(self):
            pass

    class FakeItem:
        subject = original

        def create_reply(self, subject, body):
            captured.append(subject)
            return FakeResponse()

    def fetch(ids, folder=None):
        yield FakeItem()

    backend._account = SimpleNamespace(fetch=fetch)

    backend.reply_email(ReplyEmailRequest(id="msg-1", body="Reply body"))

    assert captured == [expected]


@pytest.mark.parametrize(
    ("original", "expected"),
    [
        ("Hello", "Fwd: Hello"),
        ("Fwd: Hello", "Fwd: Hello"),
        ("FW: Hello", "FW: Hello"),
        ("Пересл: Привет", "Пересл: Привет"),
        ("Re: Hello", "Fwd: Re: Hello"),
    ],
)
def test_forward_email_does_not_stack_forward_prefixes(settings, original, expected) -> None:
    backend = EWSExchangeBackend(settings)
    captured: list[str] = []

    class FakeResponse:
        def send(self):
            pass

    class FakeItem:
        subject = original

        def create_forward(self, subject, body, to_recipients):
            captured.append(subject)
            return FakeResponse()

    def fetch(ids, folder=None):
        yield FakeItem()

    backend._account = SimpleNamespace(fetch=fetch)

    backend.forward_email(ForwardEmailRequest(id="msg-1", to=["user@example.com"]))

    assert captured == [expected]


def test_forward_email_accepts_meeting_request(settings) -> None:
    """Meeting invites fetch as MeetingRequest (IPM.Schedule.Meeting.*), not
    Message, and _fetch_item's expected_type gate must not reject them."""
    backend = EWSExchangeBackend(settings)
    captured: list[str] = []

    class FakeResponse:
        def send(self):
            pass

    # Bypass __init__ (it wants a live Account) while keeping isinstance real:
    # the type gate only fires for genuine exchangelib Items, which is why the
    # plain-FakeItem tests above never exercised it.
    meeting = object.__new__(MeetingRequest)
    meeting.subject = "Weekly team sync"
    meeting.create_forward = lambda subject, body, to_recipients: (
        captured.append(subject),
        FakeResponse(),
    )[1]

    def fetch(ids, folder=None):
        yield meeting

    backend._account = SimpleNamespace(fetch=fetch)

    backend.forward_email(ForwardEmailRequest(id="evt-1", to=["user@example.com"]))

    assert captured == ["Fwd: Weekly team sync"]


def test_forward_email_saves_draft_attaches_files_then_sends(settings, tmp_path) -> None:
    backend = EWSExchangeBackend(settings)
    attachment_path = tmp_path / "note.txt"
    attachment_path.write_text("hi")
    events: list[tuple] = []
    drafts_folder = SimpleNamespace(id="drafts-folder")
    sent_folder = SimpleNamespace(id="sent-folder")

    class FakeMessage:
        id = "sent-1"
        parent_folder_id = SimpleNamespace(id="drafts-folder")

        def attach(self, attachment):
            events.append(("attach", attachment.name))

        def send(self, copy_to_folder):
            assert copy_to_folder is sent_folder
            events.append(("send",))

    class FakeDraft:
        id = "draft-1"

    class FakeResponse:
        def save(self, folder):
            events.append(("save", folder))
            return FakeDraft()

    class FakeItem:
        subject = "Hello"

        def create_forward(self, subject, body, to_recipients):
            events.append(
                ("create_forward", subject, body, [m.email_address for m in to_recipients])
            )
            return FakeResponse()

    fetch_results = iter([FakeItem(), FakeMessage()])

    def fetch(ids, folder=None):
        yield next(fetch_results)

    backend._account = SimpleNamespace(fetch=fetch, drafts=drafts_folder, sent=sent_folder)

    result = backend.forward_email(
        ForwardEmailRequest(id="msg-1", to=["dest@example.com"], attachments=[attachment_path])
    )

    assert events == [
        ("create_forward", "Fwd: Hello", "", ["dest@example.com"]),
        ("save", drafts_folder),
        ("attach", "note.txt"),
        ("send",),
    ]
    assert result == SendResult(id=None, status="submitted")


@pytest.mark.skipif(not hasattr(os, "mkfifo"), reason="FIFOs are POSIX-only")
def test_read_attachments_rejects_fifo_without_hanging(settings, tmp_path) -> None:
    """A FIFO with no writer connected would block open() forever without O_NONBLOCK."""
    backend = EWSExchangeBackend(settings)
    fifo_path = tmp_path / "pipe"
    os.mkfifo(fifo_path)

    outcome: dict = {}

    def run() -> None:
        try:
            backend._read_attachments([fifo_path])
        except BaseException as exc:  # noqa: BLE001
            outcome["error"] = exc

    thread = threading.Thread(target=run, daemon=True)
    thread.start()
    thread.join(timeout=5)

    assert not thread.is_alive(), "_read_attachments hung opening a FIFO with no writer"
    error = outcome.get("error")
    assert isinstance(error, APIError)
    assert error.code == "validation_error"
    assert "not a regular file" in error.details[0]["reason"]


@pytest.mark.skipif(os.name != "posix", reason="/dev/null device check is POSIX-specific")
def test_read_attachments_rejects_character_device(settings) -> None:
    settings.attachment_root = Path("/")
    backend = EWSExchangeBackend(settings)

    with pytest.raises(APIError) as excinfo:
        backend._read_attachments([Path(os.devnull)])

    assert excinfo.value.code == "validation_error"
    assert "not a regular file" in excinfo.value.details[0]["reason"]


def test_read_attachments_bounds_the_read_when_a_file_grew_after_fstat(
    settings, tmp_path, monkeypatch
) -> None:
    """The size check must come from bytes actually read: a file that grows between
    fstat and read must still be rejected, and never read past the limit."""
    settings.attachment_max_size_mb = 1
    backend = EWSExchangeBackend(settings)
    oversized = tmp_path / "big.bin"
    oversized.write_bytes(b"x" * (2 * 1024 * 1024))
    real_fstat = os.fstat

    def fstat_before_growth(fd):
        info = real_fstat(fd)
        return os.stat_result((info.st_mode, *info[1:6], 0, *info[7:10]))

    monkeypatch.setattr(os, "fstat", fstat_before_growth)

    with pytest.raises(APIError) as excinfo:
        backend._read_attachments([oversized])

    assert excinfo.value.code == "validation_error"
    assert "EXCHANGE_ATTACHMENT_MAX_SIZE_MB=1" in excinfo.value.details[0]["reason"]
    assert f"more than {1024 * 1024} bytes" in excinfo.value.details[0]["reason"]


class _FakeFolder:
    def __init__(self, name: str, id_: str = "folder-1", is_distinguished: bool = False) -> None:
        self.name = name
        self.id = id_
        self.is_distinguished = is_distinguished
        self.parent = None
        self.saved_update_fields: list[str] | None = None
        self.delete_type: str | None = None

    def save(self, update_fields=None):
        self.saved_update_fields = update_fields

    def delete(self, delete_type=None):
        self.delete_type = delete_type


@pytest.mark.parametrize("action", ["rename", "delete"])
@pytest.mark.parametrize("folder_id", ["inbox-id", "calendar-id", "user-id"])
def test_folder_mutations_check_distinguished_ids_not_display_names(
    settings, monkeypatch, folder_account, action, folder_id
) -> None:
    backend = EWSExchangeBackend(settings)
    backend._account = folder_account
    root = folder_account.root
    inbox = Inbox(
        root=root, id="inbox-id", name="Inbox", _distinguished_id=DistinguishedFolderId(id="inbox")
    )
    calendar = Calendar(
        root=root,
        id="calendar-id",
        name="Calendar",
        _distinguished_id=DistinguishedFolderId(id="calendar"),
    )
    projects = Folder(root=root, id="projects-id", name="Projects")
    user_inbox = Inbox(parent=projects, id="user-id", name="Inbox")
    root._subfolders = {f.id: f for f in (inbox, calendar, projects, user_inbox)}
    writes = []

    def get_folders(self, payload_func, items, **kwargs):
        [requested] = items
        folder = root.get_folder(requested)
        yield from _folder_response(folder.id, folder.name, folder.CONTAINER_CLASS)

    monkeypatch.setattr(GetFolder, "_chunked_get_elements", get_folders)
    monkeypatch.setattr(Folder, "save", lambda self, **kw: writes.append(("rename", self.id)))
    monkeypatch.setattr(Folder, "delete", lambda self, **kw: writes.append(("delete", self.id)))

    def mutate():
        if action == "rename":
            return backend.rename_folder(RenameFolderRequest(folder=folder_id, name="New"))
        return backend.delete_folder(DeleteFolderRequest(folder=folder_id))

    if folder_id == "user-id":
        assert mutate().id == folder_id
        assert writes == [(action, folder_id)]
    else:
        with pytest.raises(APIError) as excinfo:
            mutate()
        assert excinfo.value.code == "validation_error"
        assert writes == []


def _account_with_inbox(folder):
    root = SimpleNamespace(get_folder=lambda ref: folder if ref.id == folder.id else None)
    return SimpleNamespace(root=root, inbox=folder)


def test_folder_mutations_stop_if_the_hierarchy_is_unreadable(settings) -> None:
    def denied(folder):
        raise ErrorAccessDenied("hierarchy unavailable")

    backend = EWSExchangeBackend(settings)
    folder = _FakeFolder(name="Shared")
    backend._account = SimpleNamespace(inbox=folder, root=SimpleNamespace(get_folder=denied))
    with pytest.raises(APIError) as excinfo:
        backend.rename_folder(RenameFolderRequest(folder="inbox", name="New"))
    assert excinfo.value.code == "permission_denied"
    assert folder.name == "Shared"
    assert folder.saved_update_fields is None


def test_rename_folder_renames_and_returns_new_path(settings) -> None:
    backend = EWSExchangeBackend(settings)
    folder = _FakeFolder(name="Марафон")
    backend._account = _account_with_inbox(folder)

    result = backend.rename_folder(RenameFolderRequest(folder="inbox", name="Marathon"))

    assert folder.name == "Marathon"
    assert folder.saved_update_fields == ["name"]
    assert result == ActionResult(id="folder-1", status="renamed", path="Marathon")


def test_rename_folder_rejects_distinguished_folder(settings) -> None:
    """Renaming Inbox/Calendar/etc. would succeed server-side but is never what a
    caller actually wants -- refuse it client-side with a clear error instead."""
    backend = EWSExchangeBackend(settings)
    folder = _FakeFolder(name="Inbox", is_distinguished=True)
    backend._account = _account_with_inbox(folder)

    with pytest.raises(APIError) as excinfo:
        backend.rename_folder(RenameFolderRequest(folder="inbox", name="Something"))

    assert excinfo.value.code == "validation_error"
    assert folder.name == "Inbox"
    assert folder.saved_update_fields is None


def test_rename_folder_maps_exception_from_save(settings) -> None:
    backend = EWSExchangeBackend(settings)

    class FailingFolder(_FakeFolder):
        def save(self, update_fields=None):
            raise UnauthorizedError("access denied")

    folder = FailingFolder(name="Old")
    backend._account = _account_with_inbox(folder)

    with pytest.raises(AuthFailedError):
        backend.rename_folder(RenameFolderRequest(folder="inbox", name="New"))


def test_delete_folder_soft_deletes_by_default(settings) -> None:
    backend = EWSExchangeBackend(settings)
    folder = _FakeFolder(name="Old Folder", id_="folder-99")
    backend._account = _account_with_inbox(folder)

    result = backend.delete_folder(DeleteFolderRequest(folder="inbox"))

    assert folder.delete_type == MOVE_TO_DELETED_ITEMS
    assert result == ActionResult(id="folder-99", status="deleted")


def test_delete_folder_hard_deletes_when_requested(settings) -> None:
    backend = EWSExchangeBackend(settings)
    folder = _FakeFolder(name="Old Folder", id_="folder-99")
    backend._account = _account_with_inbox(folder)

    backend.delete_folder(DeleteFolderRequest(folder="inbox", hard_delete=True))

    assert folder.delete_type == HARD_DELETE


def test_delete_folder_rejects_distinguished_folder(settings) -> None:
    backend = EWSExchangeBackend(settings)
    folder = _FakeFolder(name="Inbox", is_distinguished=True)
    backend._account = _account_with_inbox(folder)

    with pytest.raises(APIError) as excinfo:
        backend.delete_folder(DeleteFolderRequest(folder="inbox"))

    assert excinfo.value.code == "validation_error"
    assert folder.delete_type is None


def test_delete_folder_maps_exception_from_delete(settings) -> None:
    backend = EWSExchangeBackend(settings)

    class FailingFolder(_FakeFolder):
        def delete(self, delete_type=None):
            raise UnauthorizedError("access denied")

    folder = FailingFolder(name="Old")
    backend._account = _account_with_inbox(folder)

    with pytest.raises(AuthFailedError):
        backend.delete_folder(DeleteFolderRequest(folder="inbox"))


def _bound_inbox() -> Inbox:
    """A real Inbox folder bound to just enough fake account to compile EWS restriction XML."""
    account = SimpleNamespace(version=Version(build=EXCHANGE_2016))
    root = SimpleNamespace(account=account, is_deleteable=False)
    return Inbox(root=root)


def test_search_emails_from_address_filter_uses_author_field_not_a_subfield(settings) -> None:
    """'author' is a MailboxField, not an IndexedField: EWS rejects a '__email_address'
    subfield path with 'Unknown field path', so filtering must target 'author' itself
    (see the __iexact lookup)."""
    backend = EWSExchangeBackend(settings)
    captured: dict = {}

    class FakeQuerySet:
        def only(self, *fields):
            return self

        def order_by(self, *args):
            return self

        def filter(self, restriction):
            captured["restriction"] = restriction
            return self

        def __getitem__(self, item):
            return []

    account = _fake_account_for_folder_resolution(object())
    account.inbox = FakeQuerySet()
    backend._account = account

    backend.search_emails(SearchEmailsRequest(folder="Inbox", from_address="foo@example.com"))

    assert captured["restriction"] == Q(author__iexact="foo@example.com")

    inbox = _bound_inbox()
    restriction = Restriction(
        captured["restriction"], folders=[inbox], applies_to=Restriction.ITEMS
    )
    xml = restriction.to_xml(version=inbox.account.version)
    assert (
        xml.find(".//{http://schemas.microsoft.com/exchange/services/2006/types}FieldURI").get(
            "FieldURI"
        )
        == "message:From"
    )


def test_search_category_serializes_one_category_as_ews_equality(settings) -> None:
    inbox = _bound_inbox()
    backend = EWSExchangeBackend(settings)
    query = backend._mail_restrictions(SearchEmailsRequest(category="На проверке"))
    restriction = Restriction(query, folders=[inbox], applies_to=Restriction.ITEMS)
    xml = restriction.to_xml(version=inbox.account.version)
    ns = {"t": "http://schemas.microsoft.com/exchange/services/2006/types"}

    assert xml.find("t:IsEqualTo/t:FieldURI", ns).get("FieldURI") == "item:Categories"
    assert xml.find("t:IsEqualTo/t:FieldURIOrConstant/t:Constant", ns).get("Value") == "На проверке"


def test_author_email_address_subfield_path_is_rejected_by_ews() -> None:
    """Regression guard: confirms the old, buggy filter key really is invalid EWS syntax."""
    inbox = _bound_inbox()
    restriction = Restriction(
        Q(author__email_address="foo@example.com"), folders=[inbox], applies_to=Restriction.ITEMS
    )

    with pytest.raises(Exception, match="Unknown field path 'author__email_address'"):
        restriction.to_xml(version=inbox.account.version)


def test_search_emails_raises_auth_failed_instead_of_swallowing_it(settings) -> None:
    """Regression guard: an auth failure while searching must surface as AuthFailedError,
    not get treated as 'no results'."""
    backend = EWSExchangeBackend(settings)

    class FailingQuerySet:
        def order_by(self, *args):
            return self

        def filter(self, *args, **kwargs):
            raise UnauthorizedError("access denied")

    account = _fake_account_for_folder_resolution(object())
    account.inbox = FailingQuerySet()
    backend._account = account

    with pytest.raises(AuthFailedError):
        backend.search_emails(SearchEmailsRequest(query="hello", folder="inbox"))


def test_search_emails_matches_subject_or_body_or_sender_in_one_pass(settings) -> None:
    """Regression guard: search_emails used to check subject first and only fall
    back to text_body when subject had zero hits, silently dropping body-only
    matches whenever anything else in the folder matched on subject. The
    filter must now search subject, text_body, and sender together."""
    backend = EWSExchangeBackend(settings)
    captured: dict = {}

    class FakeQuerySet:
        def filter(self, restriction):
            captured["restriction"] = restriction
            return self

        def only(self, *fields):
            return self

        def order_by(self, *args):
            return self

        def __getitem__(self, item):
            return []

    account = _fake_account_for_folder_resolution(object())
    account.inbox = FakeQuerySet()
    backend._account = account

    backend.search_emails(SearchEmailsRequest(query="hello", folder="inbox"))

    restriction_text = str(captured["restriction"])
    assert "subject" in restriction_text
    assert "text_body" in restriction_text
    assert "author" in restriction_text


def test_add_attachment_attaches_through_the_validated_read_path(settings, tmp_path) -> None:
    backend = EWSExchangeBackend(settings)
    attachment_path = tmp_path / "note.txt"
    attachment_path.write_text("hi")
    attached: list[str] = []

    class FakeItem(Message):
        def attach(self, attachment):
            attached.append(attachment.name)

    item = FakeItem()

    def fetch(ids, folder=None):
        yield item

    backend._account = SimpleNamespace(fetch=fetch)

    from outlook_mcp.models import AddAttachmentRequest

    result = backend.add_attachment(AddAttachmentRequest(email_id="msg-1", path=attachment_path))

    assert attached == ["note.txt"]
    assert result.updated_fields == ["attachments"]


def test_delete_attachment_detaches_the_matching_attachment_only(settings) -> None:
    backend = EWSExchangeBackend(settings)
    detached: list[str] = []

    def make_attachment(att_id):
        return SimpleNamespace(attachment_id=SimpleNamespace(id=att_id), name=att_id)

    class FakeItem(Message):
        pass

    item = FakeItem()
    item.attachments = [make_attachment("att-1"), make_attachment("att-2")]
    item.detach = lambda attachment: detached.append(attachment.name)

    def fetch(ids, folder=None):
        yield item

    backend._account = SimpleNamespace(fetch=fetch)

    from outlook_mcp.models import DeleteAttachmentRequest

    backend.delete_attachment(DeleteAttachmentRequest(email_id="msg-1", attachment_id="att-2"))

    assert detached == ["att-2"]


def test_delete_attachment_reports_an_unknown_id_as_not_found(settings) -> None:
    backend = EWSExchangeBackend(settings)

    class FakeItem(Message):
        pass

    item = FakeItem()
    item.attachments = []

    def fetch(ids, folder=None):
        yield item

    backend._account = SimpleNamespace(fetch=fetch)

    from outlook_mcp.models import DeleteAttachmentRequest

    with pytest.raises(NotFoundError):
        backend.delete_attachment(DeleteAttachmentRequest(email_id="msg-1", attachment_id="nope"))


def test_bulk_move_reports_per_item_results_without_failing_the_batch(settings) -> None:
    """One bad id out of a batch must not undo or hide the moves that worked."""
    backend = EWSExchangeBackend(settings)

    def bulk_move(ids, to_folder):
        return [("new-1", "ck"), ErrorItemNotFound("gone"), ("new-3", "ck")]

    account = _fake_account_for_folder_resolution(object())
    account.inbox = object()
    account.bulk_move = bulk_move
    backend._account = account

    from outlook_mcp.models import BulkMoveEmailsRequest

    result = backend.move_emails(BulkMoveEmailsRequest(ids=["a", "b", "c"], folder="inbox"))

    assert [(r.id, r.new_id) for r in result.succeeded] == [("a", "new-1"), ("c", "new-3")]
    assert [(f.id, f.error) for f in result.failed] == [("b", "not_found")]


def test_bulk_delete_maps_soft_and_hard_delete_types(settings) -> None:
    backend = EWSExchangeBackend(settings)
    captured: list[str] = []

    def bulk_delete(ids, delete_type):
        captured.append(delete_type)
        return [True for _ in ids]

    backend._account = SimpleNamespace(bulk_delete=bulk_delete)

    from outlook_mcp.models import BulkDeleteEmailsRequest

    backend.delete_emails(BulkDeleteEmailsRequest(ids=["a"]))
    backend.delete_emails(BulkDeleteEmailsRequest(ids=["a"], hard_delete=True))

    assert captured == [MOVE_TO_DELETED_ITEMS, HARD_DELETE]


def test_bulk_move_to_a_public_folder_still_gives_every_id_a_verdict(settings) -> None:
    """Moving into a public folder returns no per-item ids at all; every input
    id must still come back as succeeded rather than the call crashing."""
    backend = EWSExchangeBackend(settings)
    account = _fake_account_for_folder_resolution(object())
    account.inbox = object()
    account.bulk_move = lambda ids, to_folder: []
    backend._account = account

    from outlook_mcp.models import BulkMoveEmailsRequest

    result = backend.move_emails(BulkMoveEmailsRequest(ids=["a", "b"], folder="inbox"))

    assert [r.id for r in result.succeeded] == ["a", "b"]
    assert result.failed == []


def test_search_emails_retries_without_the_body_leg_when_the_server_rejects_it(
    settings,
) -> None:
    """Live Exchange 2019 rejects a substring restriction on item:TextBody with
    ErrorUnsupportedPathForQuery, which used to kill the whole search."""
    backend = EWSExchangeBackend(settings)
    attempts: list[str] = []

    class FakeQuerySet:
        def __init__(self, fail_on_body):
            self.fail_on_body = fail_on_body

        def filter(self, restriction):
            attempts.append(str(restriction))
            if self.fail_on_body and "text_body" in str(restriction):
                self.explode = True
            else:
                self.explode = False
            return self

        def only(self, *fields):
            return self

        def order_by(self, *args):
            return self

        def __getitem__(self, item):
            if self.explode:
                raise ErrorUnsupportedPathForQuery(
                    "The property can not be used with this type of restriction."
                )
            return []

    account = _fake_account_for_folder_resolution(object())
    account.inbox = FakeQuerySet(fail_on_body=True)
    backend._account = account

    result = backend.search_emails(SearchEmailsRequest(query="заявка", folder="inbox"))

    assert result == []
    assert len(attempts) == 2
    assert "text_body" in attempts[0]
    assert "text_body" not in attempts[1]
    assert "subject" in attempts[1]


def test_search_emails_aqs_sends_a_query_string_not_a_restriction(settings) -> None:
    """AQS goes to EWS as its own FindItem QueryString element and cannot be
    combined with a Restriction, so the substring filters must not be added."""
    backend = EWSExchangeBackend(settings)
    captured: dict = {}

    class FakeQuerySet:
        def filter(self, restriction):
            captured["restriction"] = restriction
            return self

        def only(self, *fields):
            return self

        def order_by(self, *args):
            return self

        def __getitem__(self, item):
            return []

    account = _fake_account_for_folder_resolution(object())
    account.inbox = FakeQuerySet()
    backend._account = account

    backend.search_emails(
        SearchEmailsRequest(aqs="from:ivan AND hasattachments:true", folder="inbox")
    )

    q = captured["restriction"]
    assert q.query_string == "from:ivan AND hasattachments:true"
    assert "icontains" not in str(q)


@pytest.mark.parametrize("scope", ["all", "*"])
def test_search_emails_all_scope_uses_only_mail_folders(settings, monkeypatch, scope) -> None:
    backend = EWSExchangeBackend(settings)
    mail_folder = SimpleNamespace(folder_class="IPF.Note", name="Inbox")
    other_folder = SimpleNamespace(folder_class="IPF.Appointment", name="Calendar")
    captured: dict = {}

    class FakeRoot:
        def clear_cache(self):
            pass

        def walk(self):
            return [mail_folder, other_folder]

    class FakeFolderCollection:
        def __init__(self, account, folders) -> None:
            captured["folders"] = folders

        def filter(self, restriction):
            return self

        def only(self, *fields):
            return self

        def order_by(self, *args):
            return self

        def __getitem__(self, item):
            return []

    monkeypatch.setattr(exchange_client_email, "FolderCollection", FakeFolderCollection)
    backend._account = SimpleNamespace(root=FakeRoot())

    backend.search_emails(SearchEmailsRequest(query="hello", folder=scope))

    assert captured["folders"] == [mail_folder]


def test_search_emails_maps_error_raised_while_walking_folders(settings) -> None:
    """Regression guard: account.root.walk() used to run outside the try/except,
    so an auth/network failure while walking the mailbox for a whole-mailbox
    search escaped as a raw exchangelib exception instead of an APIError."""
    backend = EWSExchangeBackend(settings)

    class PoisonRoot:
        def clear_cache(self):
            pass

        def walk(self):
            raise UnauthorizedError("access denied")

    backend._account = SimpleNamespace(root=PoisonRoot())

    with pytest.raises(AuthFailedError):
        backend.search_emails(SearchEmailsRequest(query="hello", folder="all"))


@pytest.mark.parametrize("name", [None, "Projects"])
def test_list_folders_maps_error_raised_while_walking_children(settings, name) -> None:
    """Regression guard: the recursive folder walk ran outside
    any try/except, so a failure partway through (e.g. auth expiring mid-walk)
    escaped as a raw exchangelib exception instead of an APIError."""
    from outlook_mcp.models import ListFoldersRequest

    backend = EWSExchangeBackend(settings)

    class PoisonChildren:
        def clear_cache(self):
            pass

        @property
        def children(self):
            raise UnauthorizedError("access denied")

    backend._account = SimpleNamespace(root=PoisonChildren())

    with pytest.raises(AuthFailedError):
        backend.list_folders(ListFoldersRequest(parent="root", depth=2, name=name))
