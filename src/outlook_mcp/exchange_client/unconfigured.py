from __future__ import annotations

from typing import NoReturn

from ..config import Settings
from ..errors import ExchangeUnavailableError
from ..models import (
    ActionResult,
    AddAttachmentRequest,
    AttachmentResult,
    AvailabilityResult,
    BulkCategorizeEmailsRequest,
    BulkDeleteEmailsRequest,
    BulkDeleteEventsRequest,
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
    CreateFolderRequest,
    CreateInboxRuleRequest,
    CreateReplyDraftRequest,
    DelegateInfo,
    DeleteAttachmentRequest,
    DeleteContactRequest,
    DeleteFolderRequest,
    DeleteInboxRuleRequest,
    DraftEmailRequest,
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


class UnconfiguredExchangeBackend:
    def __init__(self, settings: Settings) -> None:
        self.settings = settings

    def _raise(self) -> NoReturn:
        raise ExchangeUnavailableError(
            "exchange backend is not configured; provide a real EWS-backed implementation"
        )

    def ping(self) -> PingResult:
        self._raise()

    def get_mailbox_info(self) -> MailboxInfo:
        self._raise()

    def get_out_of_office(self) -> OutOfOfficeSettings:
        self._raise()

    def list_delegates(self) -> list[DelegateInfo]:
        self._raise()

    def list_inbox_rules(self) -> list[InboxRule]:
        self._raise()

    def create_inbox_rule(self, request: CreateInboxRuleRequest) -> InboxRule:
        self._raise()

    def update_inbox_rule(self, request: UpdateInboxRuleRequest) -> InboxRule:
        self._raise()

    def delete_inbox_rule(self, request: DeleteInboxRuleRequest) -> ActionResult:
        self._raise()

    def set_out_of_office(self, request: OutOfOfficeSettings) -> OutOfOfficeSettings:
        self._raise()

    def get_emails(self, request: GetEmailsRequest) -> GetEmailsResult:
        self._raise()

    def send_email(self, request: SendEmailRequest) -> SendResult:
        self._raise()

    def get_thread(self, request: GetThreadRequest) -> Thread:
        self._raise()

    def search_emails(self, request: SearchEmailsRequest) -> list[EmailSummary]:
        self._raise()

    def reply_email(self, request: ReplyEmailRequest) -> SendResult:
        self._raise()

    def forward_email(self, request: ForwardEmailRequest) -> SendResult:
        self._raise()

    def move_emails(self, request: BulkMoveEmailsRequest) -> BulkResult:
        self._raise()

    def copy_emails(self, request: BulkMoveEmailsRequest) -> BulkResult:
        self._raise()

    def delete_emails(self, request: BulkDeleteEmailsRequest) -> BulkResult:
        self._raise()

    def mark_emails(self, request: BulkMarkEmailsRequest) -> BulkResult:
        self._raise()

    def categorize_emails(self, request: BulkCategorizeEmailsRequest) -> BulkResult:
        self._raise()

    def list_categories(self, request: ListCategoriesRequest) -> list[CategoryUsage]:
        self._raise()

    def list_folders(self, request: ListFoldersRequest) -> list[FolderInfo]:
        self._raise()

    def create_folder(self, request: CreateFolderRequest) -> ActionResult:
        self._raise()

    def rename_folder(self, request: RenameFolderRequest) -> ActionResult:
        self._raise()

    def delete_folder(self, request: DeleteFolderRequest) -> ActionResult:
        self._raise()

    def create_draft(self, request: DraftEmailRequest) -> ActionResult:
        self._raise()

    def create_reply_draft(self, request: CreateReplyDraftRequest) -> ActionResult:
        self._raise()

    def update_draft(self, request: UpdateDraftRequest) -> ActionResult:
        self._raise()

    def send_draft(self, request: SendDraftRequest) -> SendResult:
        self._raise()

    def confirm_submission(self, result: SendResult, timeout_seconds: int) -> SendResult:
        self._raise()

    def add_attachment(self, request: AddAttachmentRequest) -> ActionResult:
        self._raise()

    def delete_attachment(self, request: DeleteAttachmentRequest) -> ActionResult:
        self._raise()

    def get_attachment(self, request: GetAttachmentRequest) -> AttachmentResult:
        self._raise()

    def get_email_mime(self, request: GetEmailMimeRequest) -> EmailMimeResult:
        self._raise()

    def list_events(self, request: ListEventsRequest) -> list[CalendarEvent]:
        self._raise()

    def get_event(self, request: GetEventRequest) -> CalendarEvent:
        self._raise()

    def create_event(self, request: CreateEventRequest) -> CreateEventResult:
        self._raise()

    def update_event(self, request: UpdateEventRequest) -> ActionResult:
        self._raise()

    def find_free_slots(self, request: FindFreeSlotsRequest) -> list[FreeSlot]:
        self._raise()

    def delete_events(self, request: BulkDeleteEventsRequest) -> BulkResult:
        self._raise()

    def respond_to_invites(self, request: BulkRespondToInvitesRequest) -> BulkResult:
        self._raise()

    def get_my_availability(self, request: GetAvailabilityRequest) -> AvailabilityResult:
        self._raise()

    def list_calendars(self) -> list[CalendarInfo]:
        self._raise()

    def list_room_lists(self) -> list[RoomListInfo]:
        self._raise()

    def list_rooms(self, request: ListRoomsRequest) -> list[RoomInfo]:
        self._raise()

    def search_contacts(self, request: SearchContactsRequest) -> list[ContactSummary]:
        self._raise()

    def get_contact(self, request: GetContactRequest) -> ContactFull:
        self._raise()

    def create_contact(self, request: CreateContactRequest) -> ActionResult:
        self._raise()

    def update_contact(self, request: UpdateContactRequest) -> ActionResult:
        self._raise()

    def delete_contact(self, request: DeleteContactRequest) -> ActionResult:
        self._raise()
