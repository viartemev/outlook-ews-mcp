from __future__ import annotations

from datetime import UTC, datetime, timedelta
from pathlib import Path

import pytest

from outlook_mcp.config import Settings
from outlook_mcp.exchange_client import ExchangeClient
from outlook_mcp.models import (
    ActionResult,
    AddAttachmentRequest,
    AttachmentResult,
    AvailabilityResult,
    BulkCategorizeEmailsRequest,
    BulkDeleteEmailsRequest,
    BulkDeleteEventsRequest,
    BulkItemResult,
    BulkMarkEmailsRequest,
    BulkMoveEmailsRequest,
    BulkRespondToInvitesRequest,
    BulkResult,
    CalendarEvent,
    CalendarInfo,
    CategoryUsage,
    ContactFull,
    ContactSummary,
    CreateContactRequest,
    CreateEventRequest,
    CreateEventResult,
    CreateInboxRuleRequest,
    CreateReplyDraftRequest,
    DelegateInfo,
    DeleteAttachmentRequest,
    DeleteContactRequest,
    DeleteFolderRequest,
    DeleteInboxRuleRequest,
    DraftEmailRequest,
    EmailAddress,
    EmailFull,
    EmailMimeResult,
    EmailSummary,
    FindFreeSlotsRequest,
    FolderInfo,
    ForwardEmailRequest,
    FreeSlot,
    GetAttachmentRequest,
    GetAvailabilityRequest,
    GetContactRequest,
    GetEmailMimeRequest,
    GetEmailsRequest,
    GetEmailsResult,
    GetEventRequest,
    GetThreadRequest,
    InboxRule,
    ListCategoriesRequest,
    ListEventsRequest,
    ListFoldersRequest,
    ListRoomsRequest,
    MailboxInfo,
    OutOfOfficeSettings,
    PingResult,
    RenameFolderRequest,
    ReplyEmailRequest,
    RoomInfo,
    RoomListInfo,
    SearchContactsRequest,
    SearchEmailsRequest,
    SendDraftRequest,
    SendEmailRequest,
    SendResult,
    Thread,
    UpdateContactRequest,
    UpdateDraftRequest,
    UpdateEventRequest,
    UpdateInboxRuleRequest,
)


class FakeExchangeBackend:
    def ping(self) -> PingResult:
        return PingResult(
            status="ok",
            server="https://mail.example.com/EWS/Exchange.asmx",
            version="2019",
            latency_ms=42,
        )

    def get_mailbox_info(self) -> MailboxInfo:
        return MailboxInfo(
            email_address="user@example.com",
            display_name="Test User",
            timezone="Europe/Moscow",
            mailbox_size_mb=256.5,
            quota_mb=1024,
            exchange_version="2019",
        )

    def list_delegates(self) -> list[DelegateInfo]:
        return [DelegateInfo(email="assistant@example.com", display_name="Assistant")]

    def list_inbox_rules(self) -> list[InboxRule]:
        return [InboxRule(id="rule-1", display_name="From boss", priority=1, is_enabled=True)]

    def create_inbox_rule(self, request: CreateInboxRuleRequest) -> InboxRule:
        return InboxRule(
            id="rule-new",
            display_name=request.display_name,
            priority=request.priority,
            is_enabled=request.is_enabled,
            conditions=request.conditions,
            actions=request.actions,
        )

    def update_inbox_rule(self, request: UpdateInboxRuleRequest) -> InboxRule:
        return InboxRule(
            id=request.id,
            display_name="From boss",
            priority=request.priority or 1,
            is_enabled=request.is_enabled if request.is_enabled is not None else True,
        )

    def delete_inbox_rule(self, request: DeleteInboxRuleRequest) -> ActionResult:
        return ActionResult(id=request.id, status="deleted")

    def get_out_of_office(self) -> OutOfOfficeSettings:
        return OutOfOfficeSettings(state="disabled")

    def set_out_of_office(self, request: OutOfOfficeSettings) -> OutOfOfficeSettings:
        return request

    def search_emails(self, request: SearchEmailsRequest) -> list[EmailSummary]:
        return [
            EmailSummary(
                id="email-1",
                subject=request.subject or request.query or request.aqs or "Hello",
                **{"from": {"email": "sender@example.com", "name": "Sender"}},
                date=datetime(2026, 4, 7, 10, 0, tzinfo=UTC),
                is_read=not request.unread_only,
                has_attachments=bool(request.has_attachments),
                preview="preview"[: request.preview_chars],
                recipient_role=request.recipient_role,
            )
        ]

    def get_emails(self, request: GetEmailsRequest) -> GetEmailsResult:
        return GetEmailsResult(
            emails=[
                EmailFull(
                    id=item_id,
                    subject="Hello",
                    **{"from": {"email": "sender@example.com", "name": "Sender"}},
                    to=[EmailAddress(email="user@example.com", name="User")],
                    date=datetime(2026, 4, 7, 10, 0, tzinfo=UTC),
                    is_read=True,
                    has_attachments=False,
                    preview="preview",
                    body_text="Body",
                    conversation_id="conv-1",
                    headers={"X-Test": "1"} if request.include_headers else {},
                )
                for item_id in request.ids
            ]
        )

    def get_email_mime(self, request: GetEmailMimeRequest) -> EmailMimeResult:
        return EmailMimeResult(
            id=request.id,
            filename="message.eml",
            size=5,
            mime_base64="aGVsbG8=",
        )

    def get_thread(self, request: GetThreadRequest) -> Thread:
        messages = [
            EmailFull(
                id=f"email-{index}",
                subject="Hello" if index == 1 else f"Re: Hello ({index})",
                **{"from": {"email": "sender@example.com", "name": "Sender"}},
                to=[EmailAddress(email="user@example.com", name="User")],
                date=datetime(2026, 4, 7, 9 + index, 0, tzinfo=UTC),
                is_read=True,
                body_text=f"Body {index}",
                conversation_id="conv-1",
            )
            for index in (1, 2)
        ]
        return Thread(
            conversation_id=request.conversation_id or "conv-1",
            subject="Hello",
            message_count=len(messages),
            messages=messages,
        )

    def send_email(self, request: SendEmailRequest) -> SendResult:
        return SendResult(id=None, status="submitted")

    def reply_email(self, request: ReplyEmailRequest) -> SendResult:
        return SendResult(id=None, status="submitted")

    def forward_email(self, request: ForwardEmailRequest) -> SendResult:
        return SendResult(id=None, status="submitted")

    def move_emails(self, request: BulkMoveEmailsRequest) -> BulkResult:
        return BulkResult(
            succeeded=[
                BulkItemResult(id=item_id, new_id=f"{item_id}-moved") for item_id in request.ids
            ]
        )

    def copy_emails(self, request: BulkMoveEmailsRequest) -> BulkResult:
        return BulkResult(
            succeeded=[
                BulkItemResult(id=item_id, new_id=f"{item_id}-copy") for item_id in request.ids
            ]
        )

    def delete_emails(self, request: BulkDeleteEmailsRequest) -> BulkResult:
        return BulkResult(succeeded=[BulkItemResult(id=item_id) for item_id in request.ids])

    def mark_emails(self, request: BulkMarkEmailsRequest) -> BulkResult:
        return BulkResult(succeeded=[BulkItemResult(id=item_id) for item_id in request.ids])

    def categorize_emails(self, request: BulkCategorizeEmailsRequest) -> BulkResult:
        return BulkResult(succeeded=[BulkItemResult(id=item_id) for item_id in request.ids])

    def list_categories(self, request: ListCategoriesRequest) -> list[CategoryUsage]:
        return [
            CategoryUsage(name="Important", count=7),
            CategoryUsage(name="Later", count=2),
        ]

    def list_folders(self, request: ListFoldersRequest) -> list[FolderInfo]:
        return [
            FolderInfo(
                id="folder-inbox",
                name="Inbox",
                path="inbox",
                unread_count=3,
                total_count=10,
                children=[],
            )
        ]

    def create_folder(self, request) -> ActionResult:
        return ActionResult(
            id="folder-new", status="created", path=f"{request.parent}/{request.name}"
        )

    def rename_folder(self, request: RenameFolderRequest) -> ActionResult:
        return ActionResult(id="folder-inbox", status="renamed", path=request.name)

    def delete_folder(self, request: DeleteFolderRequest) -> ActionResult:
        return ActionResult(id="folder-inbox", status="deleted")

    def create_draft(self, request: DraftEmailRequest) -> ActionResult:
        return ActionResult(id="draft-1", status="draft")

    def create_reply_draft(self, request: CreateReplyDraftRequest) -> ActionResult:
        return ActionResult(id="reply-draft-1", status="draft")

    def update_draft(self, request: UpdateDraftRequest) -> ActionResult:
        fields_set = request.model_fields_set
        updated_fields = [
            field
            for field in ["to", "subject", "body", "cc", "bcc", "attachments"]
            if field in fields_set
        ]
        return ActionResult(id=request.id, status="updated", updated_fields=updated_fields)

    def send_draft(self, request: SendDraftRequest) -> SendResult:
        return SendResult(
            status="submitted_unconfirmed", submission_id="submission-1", warning="Do not resend."
        )

    def confirm_submission(self, result: SendResult, timeout_seconds: int) -> SendResult:
        return result.model_copy(
            update={"id": "sent-copy-1", "status": "sent_confirmed", "warning": None}
        )

    def add_attachment(self, request: AddAttachmentRequest) -> ActionResult:
        return ActionResult(id=request.email_id, status="updated", updated_fields=["attachments"])

    def delete_attachment(self, request: DeleteAttachmentRequest) -> ActionResult:
        return ActionResult(id=request.email_id, status="updated", updated_fields=["attachments"])

    def get_attachment(self, request: GetAttachmentRequest) -> AttachmentResult:
        if request.save_path is None:
            return AttachmentResult(
                filename="test.txt", size=5, content_type="text/plain", content_base64="aGVsbG8="
            )
        return AttachmentResult(
            filename="test.txt",
            size=5,
            content_type="text/plain",
            saved_path=str(Path(request.save_path) / "test.txt"),
        )

    def list_events(self, request: ListEventsRequest) -> list[CalendarEvent]:
        return [
            CalendarEvent(
                id="event-1",
                subject="Planning",
                start=request.start,
                end=request.end,
                location="Room 1",
                organizer=EmailAddress(email="organizer@example.com", name="Organizer"),
            )
        ]

    def get_event(self, request: GetEventRequest) -> CalendarEvent:
        return CalendarEvent(
            id=request.id,
            subject="Planning",
            start=datetime(2026, 4, 8, 9, 0, tzinfo=UTC),
            end=datetime(2026, 4, 8, 10, 0, tzinfo=UTC),
            location="Room 1",
            organizer=EmailAddress(email="organizer@example.com", name="Organizer"),
        )

    def create_event(self, request: CreateEventRequest) -> CreateEventResult:
        return CreateEventResult(
            id="event-new",
            status="created",
            subject=request.subject,
            start=request.start,
            end=request.end,
            invite_sent=bool(request.attendees),
        )

    def update_event(self, request: UpdateEventRequest) -> ActionResult:
        updated_fields = [
            field
            for field in ["subject", "start", "end", "location", "body"]
            if getattr(request, field) is not None
        ]
        return ActionResult(id=request.id, status="updated", updated_fields=updated_fields)

    def delete_events(self, request: BulkDeleteEventsRequest) -> BulkResult:
        return BulkResult(succeeded=[BulkItemResult(id=item_id) for item_id in request.ids])

    def respond_to_invites(self, request: BulkRespondToInvitesRequest) -> BulkResult:
        return BulkResult(succeeded=[BulkItemResult(id=item_id) for item_id in request.ids])

    def find_free_slots(self, request: FindFreeSlotsRequest) -> list[FreeSlot]:
        return [
            FreeSlot(
                start=request.start,
                end=request.start + timedelta(hours=1),
                all_available=True,
            )
        ]

    def get_my_availability(self, request: GetAvailabilityRequest) -> AvailabilityResult:
        return AvailabilityResult(
            free_slots=[
                FreeSlot(start=request.start, end=request.end, all_available=True),
            ],
            busy_slots=[],
        )

    def list_calendars(self) -> list[CalendarInfo]:
        return [
            CalendarInfo(
                id="cal-1", name="Calendar", is_default=True, owner_email="user@example.com"
            )
        ]

    def list_room_lists(self) -> list[RoomListInfo]:
        return [RoomListInfo(name="Building A", email="buildinga@example.com")]

    def list_rooms(self, request: ListRoomsRequest) -> list[RoomInfo]:
        return [RoomInfo(name="Room 101", email="room101@example.com")]

    def search_contacts(self, request: SearchContactsRequest) -> list[ContactSummary]:
        return [
            ContactSummary(
                id="contact-1",
                display_name="Ivan Ivanov",
                email_addresses=["ivan@example.com"],
                phone_numbers=["+79990000000"],
                company="Example",
                job_title="Manager",
                department="Sales",
                source="gal",
            )
        ]

    def get_contact(self, request: GetContactRequest) -> ContactFull:
        return ContactFull(
            id=request.id,
            display_name="Ivan Ivanov",
            first_name="Ivan",
            last_name="Ivanov",
            email_addresses=[{"type": "work", "address": "ivan@example.com"}],
            phone_numbers=[{"type": "mobile", "number": "+79990000000"}],
            source="gal",
        )

    def create_contact(self, request: CreateContactRequest) -> ActionResult:
        return ActionResult(id="contact-new", status="created")

    def update_contact(self, request: UpdateContactRequest) -> ActionResult:
        return ActionResult(id=request.id, status="updated", updated_fields=["display_name"])

    def delete_contact(self, request: DeleteContactRequest) -> ActionResult:
        return ActionResult(id=request.id, status="deleted")


@pytest.fixture
def anyio_backend() -> str:
    return "asyncio"


@pytest.fixture
def settings() -> Settings:
    # _env_file=None keeps a developer's local .env out of the test run -- otherwise
    # their real EXCHANGE_* values could leak into test behavior and failure output.
    return Settings(
        _env_file=None,
        EXCHANGE_SERVER="https://mail.example.com/EWS/Exchange.asmx",
        EXCHANGE_USERNAME="DOMAIN\\user",
        EXCHANGE_PASSWORD="secret",
    )


@pytest.fixture
def client(settings: Settings) -> ExchangeClient:
    return ExchangeClient(settings=settings, backend=FakeExchangeBackend())
