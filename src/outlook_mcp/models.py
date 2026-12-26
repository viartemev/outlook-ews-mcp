from __future__ import annotations

import re
from collections.abc import Sequence
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Annotated, Any, Literal

from pydantic import (
    BaseModel,
    BeforeValidator,
    ConfigDict,
    EmailStr,
    Field,
    field_validator,
    model_validator,
)

_HHMM_RE = re.compile(r"^([01]\d|2[0-3]):[0-5]\d$")

WeekdayName = Literal["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]


def _server_address(value: Any) -> Any:
    """Normalise an address reported by Exchange for an item that already exists.

    Exchange does not always hand back SMTP. For internal senders, distribution
    lists, GAL entries and migrated mailboxes it uses routing type ``EX`` and
    returns a legacy X.500 distinguished name instead::

        /o=TANDER/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=<hex>-<alias>

    Validating those as e-mail fails, and because a folder listing builds one
    model per message, a single such message used to blow up the whole call.
    Read paths must survive whatever the server reports, so the value is passed
    through unchanged.

    It is deliberately *not* rewritten into a plausible SMTP address: a
    fabricated address could later be used as a recipient and quietly deliver
    mail to the wrong person, or to nobody at all.
    """
    if isinstance(value, str):
        return value.strip()
    return value


#: Address as reported by the server. Lenient on purpose — see ``_server_address``.
#: Outgoing addresses supplied by the caller stay ``EmailStr``: garbage must be
#: rejected before it reaches Exchange, not after.
ServerAddress = Annotated[str, BeforeValidator(_server_address), Field(min_length=1)]

# Request field descriptions are published in each tool's input schema: they are
# what the calling model reads. These recur across tools, so they live once here.
_FOLDER = (
    "Folder id from list_folders, well-known name (inbox, sent, drafts, deleted, junk, "
    "archive), top-level name, or path like 'Inbox/Projects'."
)
_EMAIL_IDS = "Ids as returned by search_emails, get_emails or get_thread."
_LOCAL_TIME = "ISO 8601; no offset = mailbox timezone."
_CALENDAR_ID = "Calendar id from list_calendars; default: main calendar."
_MAILBOX = (
    "Another mailbox's SMTP address: use its default calendar (needs server-side access). "
    "Not with calendar_id."
)
_ATTACHMENTS = "Local paths under EXCHANGE_ATTACHMENT_ROOT; relative ones resolve against it."
_HARD_DELETE = "Delete permanently instead of moving to Deleted Items."
_SIGNATURE = "Append the server-configured signature."


class ExchangeModel(BaseModel):
    model_config = ConfigDict(populate_by_name=True, extra="forbid")


class EmailAddress(ExchangeModel):
    email: ServerAddress
    name: str | None = None


class Attachment(ExchangeModel):
    id: str | None = None
    name: str
    size: int | None = None
    content_type: str | None = None
    # False for an embedded Exchange item (a forwarded email/calendar invite/contact
    # attached as an item rather than a file) -- get_attachment can only return
    # file attachments, not these.
    downloadable: bool = True


class EmailSummary(ExchangeModel):
    id: str
    subject: str
    from_: EmailAddress = Field(alias="from")
    date: datetime
    is_read: bool
    has_attachments: bool = False
    preview: str = ""
    importance: Literal["low", "normal", "high"] = "normal"
    categories: list[str] = Field(default_factory=list)
    #: On the summary rather than EmailFull, so a listing can lead straight to
    #: get_thread without fetching every message first.
    conversation_id: str | None = None
    #: How the mailbox owner is addressed, from Exchange's own delivery flags
    #: (no recipient lists fetched): "to", "cc", or None for Bcc,
    #: distribution-list mail and items with no recipients (e.g. sent mail).
    recipient_role: Literal["to", "cc"] | None = None


class EmailFull(EmailSummary):
    #: Recipient lists live here, not on EmailSummary: a 50-row listing of a
    #: mailing-list folder would otherwise carry hundreds of {name, email}
    #: objects nobody asked for.
    to: list[EmailAddress] = Field(default_factory=list)
    cc: list[EmailAddress] = Field(default_factory=list)
    bcc: list[EmailAddress] = Field(default_factory=list)
    body_text: str = ""
    body_html: str | None = None
    attachments: list[Attachment] = Field(default_factory=list)
    #: Populated only when GetEmailsRequest.include_headers is set.
    headers: dict[str, str] = Field(default_factory=dict)
    truncated: bool = False


class Thread(ExchangeModel):
    #: Absent when the thread had to be rebuilt from its subject line.
    conversation_id: str | None = None
    subject: str
    message_count: int
    #: Oldest first.
    messages: list[EmailFull] = Field(default_factory=list)
    #: More messages exist than ``limit``; the oldest were dropped.
    truncated: bool = False


class Attendee(ExchangeModel):
    email: ServerAddress
    name: str | None = None
    response_type: Literal["accept", "tentative", "decline", "unknown"] = "unknown"


class CalendarEvent(ExchangeModel):
    """An appointment as the server holds it, not as we would have created it.

    No range check here on purpose. Exchange accepts zero-length appointments,
    and placeholders created by external systems arrive that way routinely;
    reversed timestamps show up in migrated mailboxes. list_events converts a
    whole page in one pass, so refusing a single such item used to fail every
    event around it — the user lost the day, not the bad appointment. Reporting
    it back is also what lets them find and fix it. The range checks that
    matter live on the request models below, where a mistake is still ours.
    """

    id: str
    subject: str
    start: datetime
    end: datetime
    location: str | None = None
    organizer: EmailAddress
    attendees: list[Attendee] = Field(default_factory=list)
    is_all_day: bool = False
    is_recurring: bool = False
    my_response: Literal["accept", "tentative", "decline", "unknown"] = "unknown"
    online_meeting_url: str | None = None
    #: Populated by get_event only; listings return None so a week of meetings
    #: does not carry every meeting's full body.
    body: str | None = None
    reminder_minutes: int | None = None
    categories: list[str] = Field(default_factory=list)
    recurrence_pattern: dict[str, Any] | None = None
    importance: Literal["low", "normal", "high"] = "normal"
    free_busy_status: Literal[
        "free", "tentative", "busy", "oof", "working_elsewhere", "unknown"
    ] = "busy"


class RecurrencePattern(ExchangeModel):
    type: Literal["daily", "weekly", "monthly", "yearly"] = Field(
        description="monthly repeats on start's day of month, yearly on start's date."
    )
    interval: int = Field(
        ge=1, default=1, description="Repeat every N days/weeks/months; must be 1 for yearly."
    )
    end_date: date | None = Field(
        default=None, description="Last date of the series. Omit with occurrences for no end."
    )
    occurrences: int | None = Field(
        default=None, ge=1, description="Number of occurrences; alternative to end_date."
    )
    days_of_week: list[WeekdayName] | None = Field(
        default=None, description="weekly only. Default: start's weekday."
    )

    @model_validator(mode="after")
    def _validate_combination(self) -> RecurrencePattern:
        if self.end_date is not None and self.occurrences is not None:
            raise ValueError("set either end_date or occurrences, not both")
        if self.days_of_week is not None and self.type != "weekly":
            raise ValueError("days_of_week only applies to type='weekly'")
        if self.type == "yearly" and self.interval != 1:
            # exchangelib's AbsoluteYearlyPattern has no interval field -- Exchange yearly
            # recurrence always repeats every year, so any other interval can't be honored.
            raise ValueError("interval is not supported for type='yearly'")
        return self


class GetEmailsRequest(ExchangeModel):
    ids: list[str] = Field(min_length=1, max_length=50, description=_EMAIL_IDS)
    include_html: bool = Field(
        default=False, description="Also return body_html; body_text is always returned."
    )
    unique_body: bool = Field(
        default=False,
        description="Use the new content of each message, falling back to its full text.",
    )
    max_body_chars: int | None = Field(
        default=None,
        ge=100,
        le=200_000,
        description=(
            "Per-body character limit. Defaults to EXCHANGE_EMAIL_BODY_MAX_CHARS. "
            "Text and HTML share a 100,000-character batch budget."
        ),
    )
    include_headers: bool = Field(default=False, description="Also return internet headers.")


class GetThreadRequest(ExchangeModel):
    id: str | None = Field(
        default=None, description="Any message in the thread. Give id or conversation_id."
    )
    conversation_id: str | None = Field(
        default=None, description="conversation_id from a search_emails result."
    )
    folders: list[str] = Field(
        default_factory=lambda: ["inbox", "sent"],
        min_length=1,
        description="Folders to collect messages from; sent holds your own replies. " + _FOLDER,
    )
    limit: int = Field(
        default=20,
        ge=1,
        le=100,
        description="Most recent messages to return; older ones are dropped (truncated=true).",
    )

    @model_validator(mode="after")
    def validate_selector(self) -> GetThreadRequest:
        if bool(self.id) == bool(self.conversation_id):
            raise ValueError("exactly one of id or conversation_id must be provided")
        return self


class Mention(ExchangeModel):
    key: str = Field(
        pattern=r"^[A-Za-z0-9_-]+$",
        min_length=1,
        description="Referenced in body as {{mention:key}}.",
    )
    email: EmailStr = Field(description="Added to To unless already a recipient.")
    display_name: str = Field(min_length=1, description="Shown as @display_name.")


class MentionBody(ExchangeModel):
    body: str
    body_type: Literal["text", "html"] = "text"
    mentions: list[Mention] = Field(
        default_factory=list,
        description="Outlook @-mentions; each needs its {{mention:key}} token in body.",
    )

    @model_validator(mode="after")
    def validate_mentions(self) -> MentionBody:
        from .mentions import validate_mentions

        validate_mentions(self.body, self.body_type, self.mentions)
        return self


class SendEmailRequest(MentionBody):
    to: list[EmailStr] = Field(min_length=1)
    subject: str = Field(min_length=1)
    cc: list[EmailStr] = Field(default_factory=list)
    bcc: list[EmailStr] = Field(default_factory=list)
    reply_to: EmailStr | None = None
    attachments: list[Path] = Field(default_factory=list, description=_ATTACHMENTS)
    importance: Literal["low", "normal", "high"] = "normal"
    include_signature: bool = Field(default=True, description=_SIGNATURE)
    from_mailbox: EmailStr | None = Field(
        default=None,
        description="Send from this shared mailbox instead of your own; its Sent Items keeps "
        "the copy. Needs Send As rights granted on the server.",
    )


_REPLY_ALL = "Reply to the sender and all recipients instead of only the sender."


class ReplyEmailRequest(MentionBody):
    id: str
    reply_all: bool = Field(default=False, description=_REPLY_ALL)
    additional_to: list[EmailStr] = Field(default_factory=list)
    additional_cc: list[EmailStr] = Field(default_factory=list)
    attachments: list[Path] = Field(default_factory=list, description=_ATTACHMENTS)
    include_signature: bool = Field(default=True, description=_SIGNATURE)


class CreateReplyDraftRequest(ReplyEmailRequest):
    reply_all: bool = Field(default=True, description=_REPLY_ALL)


class ForwardEmailRequest(ExchangeModel):
    id: str
    to: list[EmailStr] = Field(min_length=1)
    comment: str | None = Field(
        default=None, description="Plain-text note placed above the forwarded message."
    )
    attachments: list[Path] = Field(default_factory=list, description=_ATTACHMENTS)
    include_signature: bool = Field(default=True, description=_SIGNATURE)


class InboxRuleConditions(ExchangeModel):
    #: Lenient on purpose: the server reports whatever a rule was created with,
    #: including X.500 distinguished names for internal senders. Read paths must
    #: survive that; outgoing rules use CreateInboxRuleConditions below.
    from_addresses: list[ServerAddress] = Field(default_factory=list)
    contains_sender_strings: list[str] = Field(default_factory=list)
    contains_subject_strings: list[str] = Field(default_factory=list)
    contains_subject_or_body_strings: list[str] = Field(default_factory=list)
    has_attachments: bool | None = None
    importance: Literal["low", "normal", "high"] | None = None

    def is_empty(self) -> bool:
        return not (
            self.from_addresses
            or self.contains_sender_strings
            or self.contains_subject_strings
            or self.contains_subject_or_body_strings
            or self.has_attachments is not None
            or self.importance is not None
        )


class InboxRuleActions(ExchangeModel):
    move_to_folder: str | None = None
    assign_categories: list[str] = Field(default_factory=list)
    mark_as_read: bool | None = None
    delete: bool | None = None
    forward_to: list[ServerAddress] = Field(default_factory=list)

    def is_empty(self) -> bool:
        return not (
            self.move_to_folder
            or self.assign_categories
            or self.mark_as_read is not None
            or self.delete is not None
            or self.forward_to
        )


class CreateInboxRuleConditions(InboxRuleConditions):
    #: Strict where the base is lenient: a new rule must not be created against
    #: a garbage address, only read back with one.
    from_addresses: list[EmailStr] = Field(default_factory=list)


class CreateInboxRuleActions(InboxRuleActions):
    move_to_folder: str | None = Field(default=None, description=_FOLDER)
    forward_to: list[EmailStr] = Field(default_factory=list)


class InboxRule(ExchangeModel):
    id: str | None = None
    display_name: str
    priority: int = 1
    is_enabled: bool = True
    #: Set by the server for rules it cannot fully express over EWS.
    is_not_supported: bool = False
    conditions: InboxRuleConditions = Field(default_factory=InboxRuleConditions)
    actions: InboxRuleActions = Field(default_factory=InboxRuleActions)


_RULE_BLOB = (
    "Delete desktop Outlook's rule blob (default true), which can wipe rules made "
    "in Outlook; with false, Exchange may refuse the change."
)
_RULE_ID = "Rule id from list_inbox_rules."


class CreateInboxRuleRequest(ExchangeModel):
    display_name: str = Field(min_length=1)
    priority: int = Field(default=1, ge=1, description="Evaluation order; 1 runs first.")
    is_enabled: bool = True
    conditions: CreateInboxRuleConditions
    actions: CreateInboxRuleActions
    remove_outlook_rule_blob: bool = Field(default=True, description=_RULE_BLOB)

    @model_validator(mode="after")
    def validate_rule(self) -> CreateInboxRuleRequest:
        if self.conditions.is_empty():
            raise ValueError("at least one condition is required")
        if self.actions.is_empty():
            raise ValueError("at least one action is required")
        return self


class UpdateInboxRuleRequest(ExchangeModel):
    id: str = Field(description=_RULE_ID)
    #: Only these two are updatable: a full update would have to round-trip the
    #: rule through this API's curated subset and silently drop any condition or
    #: action the subset does not model.
    is_enabled: bool | None = None
    priority: int | None = Field(default=None, ge=1, description="Evaluation order; 1 runs first.")
    remove_outlook_rule_blob: bool = Field(default=True, description=_RULE_BLOB)

    @model_validator(mode="after")
    def validate_update(self) -> UpdateInboxRuleRequest:
        if self.is_enabled is None and self.priority is None:
            raise ValueError("nothing to update: set is_enabled and/or priority")
        return self


class DeleteInboxRuleRequest(ExchangeModel):
    id: str = Field(description=_RULE_ID)
    remove_outlook_rule_blob: bool = Field(default=True, description=_RULE_BLOB)


class DelegatePermissionLevels(ExchangeModel):
    calendar: str = "None"
    inbox: str = "None"
    tasks: str = "None"
    contacts: str = "None"


class DelegateInfo(ExchangeModel):
    email: ServerAddress | None = None
    display_name: str | None = None
    permissions: DelegatePermissionLevels = Field(default_factory=DelegatePermissionLevels)
    receives_copies_of_meeting_messages: bool = False
    can_view_private_items: bool = False


class OutOfOfficeSettings(ExchangeModel):
    state: Literal["disabled", "enabled", "scheduled"] = Field(
        description="scheduled replies only between start and end."
    )
    external_audience: Literal["none", "known", "all"] = Field(
        default="all",
        description="Who outside the organisation gets external_reply; known means "
        "senders in your contacts.",
    )
    internal_reply: str | None = None
    external_reply: str | None = None
    start: datetime | None = Field(
        default=None, description="Required for state=scheduled. " + _LOCAL_TIME
    )
    end: datetime | None = Field(
        default=None, description="Required for state=scheduled. " + _LOCAL_TIME
    )

    @model_validator(mode="after")
    def validate_schedule(self) -> OutOfOfficeSettings:
        if self.state == "scheduled":
            if self.start is None or self.end is None:
                raise ValueError("state='scheduled' requires both start and end")
            if self.end <= self.start:
                raise ValueError("end must be greater than start")
        return self


class AddAttachmentRequest(ExchangeModel):
    email_id: str = Field(description="Message to attach to, usually a draft id.")
    path: Path = Field(
        description="Local file under EXCHANGE_ATTACHMENT_ROOT; a relative path is resolved "
        "against it."
    )


_ATTACHMENT_ID = "Attachment id from the attachments list of get_emails."


class DeleteAttachmentRequest(ExchangeModel):
    email_id: str
    attachment_id: str = Field(description=_ATTACHMENT_ID)


class BulkMoveEmailsRequest(ExchangeModel):
    ids: list[str] = Field(min_length=1, max_length=500, description=_EMAIL_IDS)
    folder: str = Field(min_length=1, description="Destination. " + _FOLDER)


class BulkDeleteEmailsRequest(ExchangeModel):
    ids: list[str] = Field(min_length=1, max_length=500, description=_EMAIL_IDS)
    hard_delete: bool = Field(default=False, description=_HARD_DELETE)


class BulkItemResult(ExchangeModel):
    id: str
    #: Move/copy give the item a new id; the old one is dead after the operation.
    new_id: str | None = None


class BulkItemFailure(ExchangeModel):
    id: str
    error: str
    message: str


class GetEmailsResult(ExchangeModel):
    emails: list[EmailFull] = Field(default_factory=list)
    failed: list[BulkItemFailure] = Field(default_factory=list)


class BulkResult(ExchangeModel):
    succeeded: list[BulkItemResult] = Field(default_factory=list)
    failed: list[BulkItemFailure] = Field(default_factory=list)


class ListCategoriesRequest(ExchangeModel):
    folders: list[str] = Field(
        default_factory=lambda: ["inbox"],
        min_length=1,
        description="Fallback when the mailbox has no master category list: folders whose "
        "recent messages are counted. " + _FOLDER,
    )
    limit: int = Field(
        default=200, ge=1, le=1000, description="Fallback only: recent messages per folder."
    )


class CategoryUsage(ExchangeModel):
    name: str
    count: int
    #: Outlook preset colour name; None when the mailbox master list is
    #: unavailable and counts were collected from recent messages instead.
    color: str | None = None


class ListFoldersRequest(ExchangeModel):
    parent: str | None = Field(
        default=None, description="Starting folder (default: mailbox root). " + _FOLDER
    )
    name: str | None = Field(
        default=None,
        min_length=1,
        description=(
            "Exact folder name, case-insensitive. Returns a flat list of all matches within "
            "the requested depth, without unrelated folders or subtrees."
        ),
    )
    depth: int = Field(
        default_factory=lambda data: 10 if data["name"] is not None else 2,
        ge=0,
        le=10,
        description=(
            "Levels below parent (default 2 for the tree, 10 when filtering by name). "
            "Use 1 for direct children or 0 for the parent itself."
        ),
    )


class CreateFolderRequest(ExchangeModel):
    name: str = Field(min_length=1)
    parent: str | None = Field(default="inbox", description="Defaults to Inbox. " + _FOLDER)


class RenameFolderRequest(ExchangeModel):
    folder: str = Field(min_length=1, description=_FOLDER)
    name: str = Field(min_length=1)


class DeleteFolderRequest(ExchangeModel):
    folder: str = Field(min_length=1, description=_FOLDER)
    hard_delete: bool = Field(default=False, description=_HARD_DELETE)


class DraftEmailRequest(MentionBody):
    to: list[EmailStr] = Field(min_length=1)
    subject: str = Field(min_length=1)
    cc: list[EmailStr] = Field(default_factory=list)
    bcc: list[EmailStr] = Field(default_factory=list)
    attachments: list[Path] = Field(default_factory=list, description=_ATTACHMENTS)
    include_signature: bool = Field(default=True, description=_SIGNATURE)


class UpdateDraftRequest(ExchangeModel):
    """A partial update: omitted fields are left unchanged. ``attachments``, when
    present, replaces the draft's entire attachment set (there is no add/remove
    mode -- see ``model_fields_set`` usage in ``exchange_client/email.py``'s
    ``update_draft``)."""

    id: str = Field(description="Draft id from create_draft or create_reply_draft.")
    to: list[EmailStr] | None = Field(default=None, description="Replaces the To list.")
    subject: str | None = Field(default=None, min_length=1)
    body: str | None = Field(
        default=None, description="Replaces the body; no signature is appended."
    )
    body_type: Literal["text", "html"] = "text"
    cc: list[EmailStr] | None = Field(default=None, description="Replaces the Cc list.")
    bcc: list[EmailStr] | None = Field(default=None, description="Replaces the Bcc list.")
    attachments: list[Path] | None = Field(
        default=None,
        description="Replaces all attachments; [] removes them. " + _ATTACHMENTS,
    )
    mentions: list[Mention] = Field(
        default_factory=list,
        description="@-mentions for the new body (requires body); each needs its "
        "{{mention:key}} token.",
    )

    @model_validator(mode="after")
    def validate_mentions(self) -> UpdateDraftRequest:
        from .mentions import validate_mentions

        if self.mentions and self.body is None:
            raise ValueError("mentions requires a replacement body")
        if self.body is not None:
            validate_mentions(self.body, self.body_type, self.mentions)
        return self


class SendDraftRequest(ExchangeModel):
    id: str
    confirmation_timeout_seconds: int = Field(
        default=10,
        ge=0,
        le=30,
        description="How long to look for the sent copy in Sent Items; 0 skips the check.",
    )


class SearchEmailsRequest(ExchangeModel):
    folder: str = Field(
        default="inbox",
        description="Defaults to 'inbox'. Use 'all' or '*' for all mail folders. " + _FOLDER,
    )
    query: str | None = Field(
        default=None, min_length=1, description="Substring of subject, sender or body."
    )
    aqs: str | None = Field(
        default=None,
        min_length=1,
        description="Exchange Advanced Query Syntax, e.g. 'from:anna subject:report'. "
        "Not combinable with any other filter.",
    )
    from_address: EmailStr | None = Field(default=None, description="Exact sender address.")
    subject: str | None = Field(default=None, description="Substring of the subject.")
    since: date | None = Field(
        default=None, description="Received on or after this date (mailbox timezone)."
    )
    before: date | None = Field(
        default=None, description="Received on or before this date (mailbox timezone)."
    )
    unread_only: bool = Field(default=False, description="Same as is_read=false.")
    is_read: bool | None = None
    flag_status: Literal["flagged", "complete", "none"] | None = Field(
        default=None, description="Outlook follow-up flag status."
    )
    category: str | None = Field(
        default=None, min_length=1, description="Exact name of an assigned Outlook category."
    )
    to_name: str | None = Field(
        default=None,
        min_length=1,
        description="Case-insensitive substring in the To display names.",
    )
    importance: Literal["low", "normal", "high"] | None = None
    has_attachments: bool | None = None
    recipient_role: Literal["to", "cc"] | None = Field(
        default=None, description="Mailbox owner directly in To ('to') or only in Cc ('cc')."
    )
    limit: int = Field(default=20, ge=1, le=100)
    offset: int = Field(default=0, ge=0)
    preview_chars: int = Field(
        default=0,
        ge=0,
        le=500,
        description="Characters per preview, up to 12,000 per page. Zero omits body fetching.",
    )

    @model_validator(mode="after")
    def validate_filters(self) -> SearchEmailsRequest:
        if self.unread_only and self.is_read is True:
            raise ValueError("unread_only=true cannot be combined with is_read=true")
        if self.aqs is not None and (
            self.query is not None
            or self.from_address is not None
            or self.subject is not None
            or self.since is not None
            or self.before is not None
            or self.unread_only
            or self.is_read is not None
            or self.flag_status is not None
            or self.category is not None
            or self.to_name is not None
            or self.importance is not None
            or self.has_attachments is not None
            or self.recipient_role is not None
        ):
            raise ValueError(
                "aqs cannot be combined with query, from_address, subject, since, before, "
                "unread_only, is_read, flag_status, category, to_name, importance, "
                "has_attachments or recipient_role"
            )
        return self


class GetAttachmentRequest(ExchangeModel):
    email_id: str
    attachment_id: str = Field(description=_ATTACHMENT_ID)
    save_path: Path | None = Field(
        default=None,
        description="Directory under EXCHANGE_ATTACHMENT_ROOT (absolute, or relative to "
        "it), created if missing. Omit to get the content inline instead.",
    )


class GetEmailMimeRequest(ExchangeModel):
    id: str


class EmailMimeResult(ExchangeModel):
    id: str
    filename: str
    content_type: str = "message/rfc822"
    size: int
    #: Raw RFC 822 message, base64-encoded (the source can contain arbitrary
    #: bytes -- inline attachment payloads, non-UTF-8 header encodings -- so
    #: it isn't safe to hand back as plain text).
    mime_base64: str


_FLAG_DATE = "Setting a date also flags the message. " + _LOCAL_TIME


class BulkMarkEmailsRequest(ExchangeModel):
    ids: list[str] = Field(min_length=1, max_length=500, description=_EMAIL_IDS)
    read: bool | None = Field(default=None, description="true marks read, false unread.")
    flag: Literal["flagged", "complete", "none"] | None = Field(
        default=None, description="Follow-up flag; none clears it."
    )
    importance: Literal["low", "normal", "high"] | None = None
    flag_start_date: datetime | None = Field(default=None, description=_FLAG_DATE)
    flag_due_date: datetime | None = Field(default=None, description=_FLAG_DATE)

    @model_validator(mode="after")
    def validate_flag_dates(self) -> BulkMarkEmailsRequest:
        if (
            self.flag_start_date is not None
            and self.flag_due_date is not None
            and self.flag_due_date < self.flag_start_date
        ):
            raise ValueError("flag_due_date must not be earlier than flag_start_date")
        if self.flag == "none" and (
            self.flag_start_date is not None or self.flag_due_date is not None
        ):
            raise ValueError("flag dates cannot be combined with flag='none'")
        return self


class BulkCategorizeEmailsRequest(ExchangeModel):
    ids: list[str] = Field(min_length=1, max_length=500, description=_EMAIL_IDS)
    categories: list[str] = Field(
        default_factory=list, description="Category names; mode=set with [] clears all."
    )
    mode: Literal["set", "add", "remove"] = Field(
        default="set", description="set replaces the message's categories; add/remove edit them."
    )

    @model_validator(mode="after")
    def validate_categories(self) -> BulkCategorizeEmailsRequest:
        if self.mode in {"add", "remove"} and not self.categories:
            raise ValueError(f"categories must not be empty when mode is '{self.mode}'")
        if any(not name.strip() for name in self.categories):
            raise ValueError("category names must not be blank")
        return self


#: Most events one calendar read may return; also what availability reads with.
MAX_EVENTS = 1000


class CalendarWindow(ExchangeModel):
    """A time range on one calendar: the selector list_events and availability share."""

    start: datetime = Field(description=_LOCAL_TIME)
    end: datetime = Field(description="At most 366 days after start. " + _LOCAL_TIME)
    calendar_id: str | None = Field(default=None, description=_CALENDAR_ID)
    #: View another mailbox's default calendar instead of the service account's own
    #: (requires delegate/impersonation access to that mailbox on the server side).
    #: Not combinable with calendar_id -- mailbox scoping only ever targets that
    #: mailbox's default calendar.
    mailbox: EmailStr | None = Field(default=None, description=_MAILBOX)

    @model_validator(mode="after")
    def validate_range(self) -> CalendarWindow:
        if self.end <= self.start:
            raise ValueError("end must be greater than start")
        if self.end - self.start > timedelta(days=366):
            raise ValueError("event range must not exceed 366 days")
        if self.mailbox is not None and self.calendar_id is not None:
            raise ValueError("mailbox cannot be combined with calendar_id")
        return self


class ListEventsRequest(CalendarWindow):
    include_recurring: bool = Field(
        default=True, description="Include occurrences of recurring series."
    )
    limit: int = Field(default=200, ge=1, le=MAX_EVENTS)


class GetAvailabilityRequest(CalendarWindow):
    """No include_recurring or limit: availability that skips a recurring meeting,
    or is computed from part of the window, reports busy time as free."""


_EVENT_ID = "Event id from list_events."


class GetEventRequest(ExchangeModel):
    id: str = Field(description=_EVENT_ID)
    calendar_id: str | None = Field(default=None, description=_CALENDAR_ID)
    mailbox: EmailStr | None = Field(default=None, description=_MAILBOX)

    @model_validator(mode="after")
    def validate_mailbox(self) -> GetEventRequest:
        if self.mailbox is not None and self.calendar_id is not None:
            raise ValueError("mailbox cannot be combined with calendar_id")
        return self


class WorkHours(ExchangeModel):
    start: str = Field(default="09:00", description="24-hour HH:MM, mailbox timezone.")
    end: str = Field(default="18:00", description="24-hour HH:MM, mailbox timezone.")

    @field_validator("start", "end")
    @classmethod
    def _validate_format(cls, value: str) -> str:
        if not _HHMM_RE.match(value):
            raise ValueError("must be 24-hour HH:MM, e.g. '09:00'")
        return value

    @model_validator(mode="after")
    def _validate_order(self) -> WorkHours:
        if self.end <= self.start:
            raise ValueError("end must be after start")
        return self


class CreateEventRequest(ExchangeModel):
    subject: str = Field(min_length=1)
    start: datetime = Field(description=_LOCAL_TIME)
    end: datetime = Field(description=_LOCAL_TIME)
    calendar_id: str | None = Field(default=None, description=_CALENDAR_ID)
    location: str | None = None
    body: str | None = Field(default=None, description="Plain-text description.")
    attendees: list[EmailStr] = Field(
        default_factory=list,
        description="Required attendees. If any, invitations are sent immediately.",
    )
    is_all_day: bool = Field(
        default=False,
        description="Dates only; end's date is exclusive (same date = one day).",
    )
    reminder_minutes: int | None = Field(
        default=15, ge=0, le=10080, description="Minutes before start; null for none."
    )
    recurrence: RecurrencePattern | None = None
    categories: list[str] = Field(default_factory=list)
    importance: Literal["low", "normal", "high"] = "normal"

    @model_validator(mode="after")
    def validate_range(self) -> CreateEventRequest:
        if self.end <= self.start:
            raise ValueError("end must be greater than start")
        if (
            self.recurrence
            and self.recurrence.end_date is not None
            and self.recurrence.end_date < self.start.date()
        ):
            raise ValueError("recurrence.end_date must not be before start")
        return self


class UpdateEventRequest(ExchangeModel):
    id: str = Field(description=_EVENT_ID)
    calendar_id: str | None = Field(default=None, description=_CALENDAR_ID)
    subject: str | None = None
    start: datetime | None = Field(default=None, description=_LOCAL_TIME)
    end: datetime | None = Field(default=None, description=_LOCAL_TIME)
    location: str | None = Field(default=None, description="null clears it.")
    body: str | None = Field(default=None, description="Plain text; null clears it.")
    add_attendees: list[EmailStr] = Field(
        default_factory=list, description="Invited as required attendees."
    )
    remove_attendees: list[EmailStr] = Field(
        default_factory=list, description="Removed from required and optional attendees."
    )
    reminder_minutes: int | None = Field(
        default=None, ge=0, le=10080, description="null removes the reminder."
    )
    send_updates: Literal["none", "all", "modified"] = Field(
        default="all",
        description="Who is notified: all attendees, only added/removed ones (modified), or none.",
    )

    @model_validator(mode="after")
    def validate_range(self) -> UpdateEventRequest:
        if self.start and self.end and self.end <= self.start:
            raise ValueError("end must be greater than start")
        both = {str(a).casefold() for a in self.add_attendees} & {
            str(a).casefold() for a in self.remove_attendees
        }
        if both:
            raise ValueError(
                f"an address cannot be both added and removed: {', '.join(sorted(both))}"
            )
        return self


class BulkDeleteEventsRequest(ExchangeModel):
    ids: list[str] = Field(min_length=1, max_length=50, description="Event ids from list_events.")
    calendar_id: str | None = Field(default=None, description=_CALENDAR_ID)
    notify_attendees: bool = Field(
        default=True, description="Send cancellations for meetings you organize."
    )
    cancel_message: str | None = Field(
        default=None, description="Cancellation text; used only with notify_attendees."
    )


class BulkRespondToInvitesRequest(ExchangeModel):
    ids: list[str] = Field(
        min_length=1,
        max_length=50,
        description="Calendar event ids from list_events, not ids of invitation emails.",
    )
    calendar_id: str | None = Field(default=None, description=_CALENDAR_ID)
    response: Literal["accept", "tentative", "decline"]
    message: str | None = Field(default=None, description="Optional note to the organizer.")


class FindFreeSlotsRequest(ExchangeModel):
    attendees: list[EmailStr] = Field(
        min_length=1,
        description="Everyone who must be free; your own address is not added automatically.",
    )
    duration: int = Field(ge=1, le=1440, description="Meeting length in minutes.")
    start: datetime = Field(description=_LOCAL_TIME)
    end: datetime = Field(description="At most 31 days after start. " + _LOCAL_TIME)
    work_hours: WorkHours | None = Field(
        default=None, description="Daily window for slots, applied to every day incl. weekends."
    )
    limit: int = Field(default=200, ge=1, le=1000)

    @model_validator(mode="after")
    def validate_range(self) -> FindFreeSlotsRequest:
        if self.end <= self.start:
            raise ValueError("end must be greater than start")
        if self.end - self.start > timedelta(days=31):
            raise ValueError("free-slot range must not exceed 31 days")
        return self


class FreeSlot(ExchangeModel):
    start: datetime
    end: datetime
    #: False when some attendees' availability is unknown to the server (external
    #: addresses, no free/busy rights); they are listed in unknown_attendees.
    #: Attendees known to be busy never appear on an offered slot.
    all_available: bool = True
    unknown_attendees: list[ServerAddress] = Field(default_factory=list)

    @model_validator(mode="after")
    def validate_range(self) -> FreeSlot:
        if self.end <= self.start:
            raise ValueError("end must be greater than start")
        return self


class SendResult(ExchangeModel):
    # Only a confirmed Sent Items lookup yields the new durable ID after SendItem.
    # Never use a source message or invalidated draft ID as a sent-copy ID.
    id: str | None = None
    status: str
    warning: str | None = None
    submission_id: str | None = None
    sent_copy_mailbox: str | None = None
    sent_copy_folder: str | None = None
    datetime_sent: datetime | None = None


class CreateEventResult(ExchangeModel):
    id: str
    status: str
    subject: str
    start: datetime
    end: datetime
    invite_sent: bool
    warning: str | None = None


class PingResult(ExchangeModel):
    status: Literal["ok"]
    server: str
    version: str | None = None
    latency_ms: int | None = None


class MailboxInfo(ExchangeModel):
    email_address: ServerAddress
    display_name: str
    timezone: str
    mailbox_size_mb: float | None = None
    quota_mb: float | None = None
    exchange_version: str | None = None


class FolderInfo(ExchangeModel):
    id: str | None = None
    name: str
    path: str
    unread_count: int = 0
    total_count: int = 0
    children: list[FolderInfo] = Field(default_factory=list)


class ActionResult(ExchangeModel):
    id: str
    status: str
    updated_fields: list[str] = Field(default_factory=list)
    warning: str | None = None
    new_folder: str | None = None
    new_id: str | None = None
    path: str | None = None
    #: Categories the message carries after the change.
    categories: list[str] | None = None


class AttachmentResult(ExchangeModel):
    filename: str
    size: int
    content_type: str | None = None
    #: Where the file was written; only when the request gave save_path.
    saved_path: str | None = None
    #: The attachment bytes, base64-encoded; only when the request gave no
    #: save_path. Base64 for the same reason as EmailMimeResult.mime_base64.
    content_base64: str | None = None


class CalendarInfo(ExchangeModel):
    id: str
    name: str
    is_default: bool = False
    color: str | None = None
    owner_email: ServerAddress | None = None


class RoomListInfo(ExchangeModel):
    name: str
    email: ServerAddress


class RoomInfo(ExchangeModel):
    name: str
    email: ServerAddress


class ListRoomsRequest(ExchangeModel):
    room_list: EmailStr = Field(description="Room list address from list_room_lists.")


class BusySlot(ExchangeModel):
    #: No range check, same as CalendarEvent: these are the server's appointments.
    start: datetime
    end: datetime
    subject: str


class AvailabilityResult(ExchangeModel):
    free_slots: list[FreeSlot] = Field(default_factory=list)
    busy_slots: list[BusySlot] = Field(default_factory=list)


class ContactSummary(ExchangeModel):
    id: str
    display_name: str
    email_addresses: list[str] = Field(default_factory=list)
    phone_numbers: list[str] = Field(default_factory=list)
    company: str | None = None
    job_title: str | None = None
    department: str | None = None
    source: Literal["personal", "gal"]


class ContactEmailAddress(ExchangeModel):
    type: str
    address: ServerAddress


class ContactPhoneNumber(ExchangeModel):
    type: str
    number: str


class ContactAddress(ExchangeModel):
    type: str
    street: str | None = None
    city: str | None = None
    state: str | None = None
    postal_code: str | None = None
    country: str | None = None


class ContactFull(ExchangeModel):
    id: str
    display_name: str
    first_name: str | None = None
    last_name: str | None = None
    email_addresses: list[ContactEmailAddress] = Field(default_factory=list)
    phone_numbers: list[ContactPhoneNumber] = Field(default_factory=list)
    addresses: list[ContactAddress] = Field(default_factory=list)
    company: str | None = None
    job_title: str | None = None
    department: str | None = None
    manager: str | None = None
    notes: str | None = None
    photo_url: str | None = None
    birthday: date | None = None
    source: Literal["personal", "gal"]


class SearchContactsRequest(ExchangeModel):
    query: str = Field(
        min_length=1,
        description="Name or email; personal contacts also match company and job title.",
    )
    source: Literal["personal", "gal", "all"] = Field(
        default="all",
        description="personal Contacts folder, gal (global address list), or all.",
    )
    limit: int = Field(default=10, ge=1, le=100)


class GetContactRequest(ExchangeModel):
    id: str = Field(
        description="Contact id from search_contacts; GAL entries use their email address."
    )
    source: Literal["personal", "gal"] | None = Field(
        default=None, description="Inferred when omitted: an id containing '@' is a GAL entry."
    )


class CreateContactRequest(ExchangeModel):
    display_name: str = Field(min_length=1)
    first_name: str | None = None
    last_name: str | None = None
    email: EmailStr | None = None
    phone: str | None = None
    company: str | None = None
    job_title: str | None = None
    notes: str | None = None


class UpdateContactRequest(ExchangeModel):
    """A partial update: omitted fields are left unchanged; a field explicitly
    set to ``null`` clears that value on the contact (see ``model_fields_set``
    usage in ``exchange_client/contacts.py``'s ``update_contact``)."""

    id: str = Field(description="Personal contact id from search_contacts.")
    display_name: str | None = None
    first_name: str | None = None
    last_name: str | None = None
    email: EmailStr | None = None
    phone: str | None = None
    company: str | None = None
    job_title: str | None = None
    notes: str | None = None


class DeleteContactRequest(ExchangeModel):
    id: str = Field(description="Personal contact id from search_contacts.")
    hard_delete: bool = Field(default=False, description=_HARD_DELETE)


def dump_model(
    value: BaseModel | Sequence[BaseModel] | dict[str, Any] | Sequence[dict[str, Any]],
) -> Any:
    if isinstance(value, BaseModel):
        return value.model_dump(mode="json", by_alias=True)
    if isinstance(value, list):
        return [dump_model(item) for item in value]
    if isinstance(value, dict):
        return value
    return value
