from __future__ import annotations

import inspect
from typing import get_type_hints

import pytest

from outlook_mcp import models
from outlook_mcp.errors import ExchangeUnavailableError
from outlook_mcp.exchange_client import ExchangeClient
from outlook_mcp.exchange_client.protocol import ExchangeBackend
from outlook_mcp.exchange_client.unconfigured import UnconfiguredExchangeBackend

PROTOCOL_METHODS = sorted(
    name
    for name, member in vars(ExchangeBackend).items()
    if not name.startswith("_") and callable(member)
)


def _sample_arguments(method_name: str) -> list[object]:
    """Build the arguments a protocol method expects, from its type hints."""
    hints = get_type_hints(getattr(ExchangeBackend, method_name))
    hints.pop("return")
    samples: dict[type, object] = {
        int: 0,
        models.SendResult: models.SendResult(status="submitted"),
        models.GetEmailsRequest: models.GetEmailsRequest(ids=["email-1"]),
        models.GetThreadRequest: models.GetThreadRequest(id="email-1"),
        models.SearchEmailsRequest: models.SearchEmailsRequest(query="hello"),
        models.SendEmailRequest: models.SendEmailRequest(
            to=["user@example.com"], subject="Hi", body="Hello"
        ),
        models.ReplyEmailRequest: models.ReplyEmailRequest(id="email-1", body="Hi"),
        models.CreateReplyDraftRequest: models.CreateReplyDraftRequest(id="email-1", body="Hi"),
        models.ForwardEmailRequest: models.ForwardEmailRequest(
            id="email-1", to=["user@example.com"]
        ),
        models.ListCategoriesRequest: models.ListCategoriesRequest(),
        models.ListFoldersRequest: models.ListFoldersRequest(),
        models.CreateFolderRequest: models.CreateFolderRequest(name="Projects"),
        models.RenameFolderRequest: models.RenameFolderRequest(folder="Projects", name="Archive2"),
        models.DeleteFolderRequest: models.DeleteFolderRequest(folder="Projects"),
        models.DraftEmailRequest: models.DraftEmailRequest(
            to=["user@example.com"], subject="Hi", body="Hello"
        ),
        models.SendDraftRequest: models.SendDraftRequest(id="draft-1"),
        models.GetAttachmentRequest: models.GetAttachmentRequest(
            email_id="email-1", attachment_id="att-1"
        ),
        models.AddAttachmentRequest: models.AddAttachmentRequest(
            email_id="email-1", path="/tmp/x.txt"
        ),
        models.DeleteAttachmentRequest: models.DeleteAttachmentRequest(
            email_id="email-1", attachment_id="att-1"
        ),
        models.BulkMoveEmailsRequest: models.BulkMoveEmailsRequest(ids=["email-1"], folder="inbox"),
        models.BulkDeleteEmailsRequest: models.BulkDeleteEmailsRequest(ids=["email-1"]),
        models.UpdateDraftRequest: models.UpdateDraftRequest(id="draft-1", subject="Hi"),
        models.GetEmailMimeRequest: models.GetEmailMimeRequest(id="email-1"),
        models.BulkMarkEmailsRequest: models.BulkMarkEmailsRequest(ids=["email-1"], read=True),
        models.BulkCategorizeEmailsRequest: models.BulkCategorizeEmailsRequest(
            ids=["email-1"], categories=["Important"]
        ),
        models.ListEventsRequest: models.ListEventsRequest(
            start="2026-04-13T09:00:00+00:00", end="2026-04-13T18:00:00+00:00"
        ),
        models.GetAvailabilityRequest: models.GetAvailabilityRequest(
            start="2026-04-13T09:00:00+00:00", end="2026-04-13T18:00:00+00:00"
        ),
        models.GetEventRequest: models.GetEventRequest(id="event-1"),
        models.CreateEventRequest: models.CreateEventRequest(
            subject="Sync", start="2026-04-13T09:00:00+00:00", end="2026-04-13T10:00:00+00:00"
        ),
        models.UpdateEventRequest: models.UpdateEventRequest(id="event-1", subject="Sync"),
        models.FindFreeSlotsRequest: models.FindFreeSlotsRequest(
            attendees=["user@example.com"],
            duration=60,
            start="2026-04-13T09:00:00+00:00",
            end="2026-04-13T18:00:00+00:00",
        ),
        models.BulkDeleteEventsRequest: models.BulkDeleteEventsRequest(ids=["event-1"]),
        models.BulkRespondToInvitesRequest: models.BulkRespondToInvitesRequest(
            ids=["event-1"], response="accept"
        ),
        models.ListRoomsRequest: models.ListRoomsRequest(room_list="rooms@example.com"),
        models.SearchContactsRequest: models.SearchContactsRequest(query="ivan"),
        models.GetContactRequest: models.GetContactRequest(id="contact-1"),
        models.CreateContactRequest: models.CreateContactRequest(display_name="Ivan"),
        models.UpdateContactRequest: models.UpdateContactRequest(
            id="contact-1", display_name="Ivan"
        ),
        models.DeleteContactRequest: models.DeleteContactRequest(id="contact-1"),
        models.CreateInboxRuleRequest: models.CreateInboxRuleRequest(
            display_name="r",
            conditions=models.CreateInboxRuleConditions(has_attachments=True),
            actions=models.CreateInboxRuleActions(mark_as_read=True),
        ),
        models.UpdateInboxRuleRequest: models.UpdateInboxRuleRequest(id="r-1", is_enabled=False),
        models.DeleteInboxRuleRequest: models.DeleteInboxRuleRequest(id="r-1"),
        models.OutOfOfficeSettings: models.OutOfOfficeSettings(state="disabled"),
    }
    missing = [hint for hint in hints.values() if hint not in samples]
    assert not missing, f"no sample argument for {method_name}: {missing}"
    return [samples[hint] for hint in hints.values()]


def _invoke(target, method_name: str):
    return getattr(target, method_name)(*_sample_arguments(method_name))


@pytest.mark.parametrize("method_name", PROTOCOL_METHODS)
def test_the_unconfigured_backend_refuses_every_method(settings, method_name) -> None:
    """Every protocol method must fail the same, actionable way when no real
    backend is wired -- not with an AttributeError from a missing stub."""
    backend = UnconfiguredExchangeBackend(settings)

    with pytest.raises(ExchangeUnavailableError):
        _invoke(backend, method_name)


@pytest.mark.parametrize("method_name", PROTOCOL_METHODS)
def test_the_facade_delegates_every_method_to_the_backend(settings, method_name) -> None:
    calls: list[tuple[str, tuple[object, ...]]] = []

    class RecordingBackend:
        def __getattr__(self, name):
            def record(*args):
                calls.append((name, args))
                return None

            return record

    client = ExchangeClient(settings=settings, backend=RecordingBackend())

    _invoke(client, method_name)

    assert calls == [(method_name, tuple(_sample_arguments(method_name)))]


def test_every_protocol_method_has_a_facade_counterpart() -> None:
    for method_name in PROTOCOL_METHODS:
        facade_method = getattr(ExchangeClient, method_name, None)
        assert callable(facade_method), f"ExchangeClient is missing {method_name}()"
        expected = inspect.signature(getattr(ExchangeBackend, method_name))
        actual = inspect.signature(facade_method)
        assert list(actual.parameters) == list(expected.parameters), method_name
