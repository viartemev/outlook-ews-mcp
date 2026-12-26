from __future__ import annotations

import base64
import contextlib
import errno
import io
import logging
import os
import re
import stat
import time
from collections import Counter
from collections.abc import Iterable
from datetime import UTC, datetime, timedelta
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, BinaryIO
from uuid import uuid4

from exchangelib import Account, FileAttachment, Folder, HTMLBody, ItemAttachment, Message, Q
from exchangelib.errors import (
    ErrorAccessDenied,
    ErrorInvalidRestriction,
    ErrorItemNotFound,
    ErrorUnsupportedPathForQuery,
    ErrorUnsupportedQueryFilter,
)
from exchangelib.extended_properties import ExtendedProperty, Flag
from exchangelib.fields import InvalidField, InvalidFieldForVersion
from exchangelib.folders import FolderCollection
from exchangelib.items import (
    HARD_DELETE,
    MESSAGE_ITEM_CLASSES,
    MOVE_TO_DELETED_ITEMS,
    Item,
    MeetingMessage,
)
from exchangelib.properties import ConversationId, ItemId

from ..errors import APIError, NotFoundError, PermissionDeniedError
from ..mentions import render_mentions
from ..models import (
    ActionResult,
    AddAttachmentRequest,
    Attachment,
    AttachmentResult,
    BulkCategorizeEmailsRequest,
    BulkDeleteEmailsRequest,
    BulkItemFailure,
    BulkItemResult,
    BulkMarkEmailsRequest,
    BulkMoveEmailsRequest,
    BulkResult,
    CategoryUsage,
    CreateFolderRequest,
    CreateReplyDraftRequest,
    DeleteAttachmentRequest,
    DeleteFolderRequest,
    DraftEmailRequest,
    EmailFull,
    EmailMimeResult,
    EmailSummary,
    FolderInfo,
    ForwardEmailRequest,
    GetAttachmentRequest,
    GetEmailMimeRequest,
    GetEmailsRequest,
    GetEmailsResult,
    GetThreadRequest,
    ListCategoriesRequest,
    ListFoldersRequest,
    Mention,
    RenameFolderRequest,
    ReplyEmailRequest,
    SearchEmailsRequest,
    SendDraftRequest,
    SendEmailRequest,
    SendResult,
    Thread,
    UpdateDraftRequest,
)
from .base import BaseEWSBackend

logger = logging.getLogger(__name__)


class FlagStartDate(ExtendedProperty):
    """PidLidTaskStartDate -- the "start" half of an Outlook follow-up flag."""

    distinguished_property_set_id = "Task"
    property_id = 0x8104
    property_type = "SystemTime"


class FlagDueDate(ExtendedProperty):
    """PidLidTaskDueDate -- the "due by" half of an Outlook follow-up flag."""

    distinguished_property_set_id = "Task"
    property_id = 0x8105
    property_type = "SystemTime"


class SubmissionId(ExtendedProperty):
    """Stable correlation across the draft -> sent copy EWS item-ID change."""

    property_set_id = "a8b318c0-6eae-4c97-91aa-5ef142043c2b"
    property_name = "OutlookMcpSubmissionId"
    property_type = "String"


class MentionHeader(ExtendedProperty):
    """Outlook's recipient mention metadata, written via PS_INTERNET_HEADERS."""

    distinguished_property_set_id = "InternetHeaders"
    property_name = "X-Mentions"
    property_type = "String"


class MessageToMe(ExtendedProperty):
    """PidTagMessageToMe -- set by the store on delivery when the mailbox owner
    is a direct To recipient (not via a distribution list)."""

    property_tag = 0x0057
    property_type = "Boolean"


class MessageCcMe(ExtendedProperty):
    """PidTagMessageCcMe -- same as MessageToMe, for Cc."""

    property_tag = 0x0058
    property_type = "Boolean"


def _register(item_cls: type, field_name: str, field_cls: type[ExtendedProperty]) -> None:
    try:
        item_cls.get_field_by_fieldname(field_name)  # type: ignore[attr-defined]
    except InvalidField:
        item_cls.register(field_name, field_cls)  # type: ignore[attr-defined]


_MAIL_ITEM_TYPES = (*MESSAGE_ITEM_CLASSES, MeetingMessage)
for _item_cls in _MAIL_ITEM_TYPES:
    for _field_name, _field_cls in (
        ("flag_status", Flag),
        ("flag_start_date", FlagStartDate),
        ("flag_due_date", FlagDueDate),
        ("to_me", MessageToMe),
        ("cc_me", MessageCcMe),
    ):
        _register(_item_cls, _field_name, _field_cls)

_register(Message, "mcp_submission_id", SubmissionId)
_register(Message, "x_mentions", MentionHeader)

#: PidTagFlagStatus values: None = not flagged, 1 = completed, 2 = flagged.
_FLAG_STATUS = {"flagged": 2, "complete": 1, "none": None}

#: Failures that mean this server cannot express a restriction on
#: item:ConversationId at all -- the only case where falling back to a lossy
#: subject match is better than failing. Anything else (throttling, auth, a
#: transient timeout) must surface as itself: a fallback that quietly succeeds
#: would hand back an incomplete thread with no sign the real query never ran.
_UNSUPPORTED_RESTRICTION = (
    ErrorInvalidRestriction,
    ErrorUnsupportedPathForQuery,
    ErrorUnsupportedQueryFilter,
    InvalidFieldForVersion,
)

#: Fields EmailSummary actually reads -- restricting the fetch to these keeps
#: attachments, headers and recipient lists out of a listing. author/sender/
#: categories are complex fields, so exchangelib still follows FindItem with one
#: batched GetItem; what matters is what that GetItem carries.
_EMAIL_SUMMARY_FIELDS = (
    "subject",
    "author",
    "sender",
    "datetime_received",
    "datetime_sent",
    "datetime_created",
    "is_read",
    "has_attachments",
    "importance",
    "categories",
    "conversation_id",
    "to_me",
    "cc_me",
)

#: Everything EmailFull reads apart from the body and headers, which depend on
#: the request and the server version (see _email_read_fields). A bare GetItem
#: would instead carry every field the server knows -- ~100 per message, the
#: whole MIME content included.
_EMAIL_FULL_FIELDS = (
    *_EMAIL_SUMMARY_FIELDS,
    "to_recipients",
    "cc_recipients",
    "bcc_recipients",
    "attachments",
)


_EMAIL_PREVIEW_BUDGET = 12_000
_EMAIL_BATCH_BODY_BUDGET = 100_000

_DIRECTORY_FLAGS = os.O_RDONLY | getattr(os, "O_DIRECTORY", 0) | getattr(os, "O_NOFOLLOW", 0)
#: O_NONBLOCK keeps open() from hanging forever on a FIFO with no writer connected;
#: POSIX applies it only to FIFOs/devices/sockets, never to the plain files that pass.
_SOURCE_FILE_FLAGS = os.O_RDONLY | getattr(os, "O_NONBLOCK", 0) | getattr(os, "O_NOFOLLOW", 0)


def _invalid_paths(field: str, message: str, reasons: list[str]) -> APIError:
    return APIError(
        "validation_error",
        message,
        details=[{"field": field, "reason": reason} for reason in reasons],
    )


def _open_beneath(root: Path, relative: Path, flags: int) -> int:
    """Open root/relative without following a symlink at any path component.

    A path check alone cannot stop a local process from swapping a component for a
    symlink between the check and open(); walking from an opened root directory with
    O_NOFOLLOW at every step can.
    """
    current = os.open(root, _DIRECTORY_FLAGS)
    try:
        for part in relative.parts[:-1]:
            next_fd = os.open(part, _DIRECTORY_FLAGS, dir_fd=current)
            os.close(current)
            current = next_fd
        return os.open(relative.parts[-1] if relative.parts else ".", flags, dir_fd=current)
    finally:
        os.close(current)


class _BodyText(HTMLParser):
    _BLOCK_TAGS = {
        "br",
        "blockquote",
        "div",
        "h1",
        "h2",
        "h3",
        "h4",
        "h5",
        "h6",
        "hr",
        "li",
        "p",
        "pre",
        "table",
        "tr",
    }
    _HIDDEN_TAGS = {"head", "script", "style"}
    _CELL_TAGS = {"td", "th"}
    _PADDING = " \u200b\u200c\u200d\u2060\ufeff"

    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []
        self.hidden = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in self._HIDDEN_TAGS:
            self.hidden += 1
        elif tag in self._BLOCK_TAGS:
            self.handle_data("\n")
        elif tag in self._CELL_TAGS:
            self.handle_data(" ")

    def handle_endtag(self, tag: str) -> None:
        if tag in self._HIDDEN_TAGS:
            self.hidden = max(0, self.hidden - 1)
        elif tag in self._BLOCK_TAGS:
            self.handle_data("\n")
        elif tag in self._CELL_TAGS:
            self.handle_data(" ")

    def handle_data(self, data: str) -> None:
        if not self.hidden:
            self.parts.append(data)

    @classmethod
    def from_html(cls, html: str) -> str:
        parser = cls()
        parser.feed(html)
        parser.close()
        lines = (" ".join(line.split()) for line in "".join(parser.parts).splitlines())
        return "\n".join(line for line in lines if line.strip(cls._PADDING))


#: What get_thread's candidate pass actually reads: enough to dedup across
#: folders, sort by arrival and match subjects. Bodies come later, in one bulk
#: fetch for only the messages that survive the limit -- see
#: _fetch_thread_bodies.
_THREAD_CANDIDATE_FIELDS = (
    "subject",
    "conversation_id",
    "datetime_received",
    "datetime_sent",
    "datetime_created",
)

#: Reply/forward markers Outlook writes, in the locales this server sees. The
#: optional bracketed number covers the counted form Exchange sometimes uses
#: ("Re[2]: ").
_REPLY_PREFIX_RE = re.compile(r"^\s*(?:re|ответ|отв)\s*(?:\[\d+\])?\s*:", re.IGNORECASE)
_FORWARD_PREFIX_RE = re.compile(r"^\s*(?:fw|fwd|пересл)\s*(?:\[\d+\])?\s*:", re.IGNORECASE)


def reply_subject(value: str | None) -> str:
    """Prefix with ``Re:`` unless the subject already carries a reply marker."""
    subject = (value or "").strip()
    return subject if _REPLY_PREFIX_RE.match(subject) else f"Re: {subject}".strip()


def forward_subject(value: str | None) -> str:
    """Prefix with ``Fwd:`` unless the subject already carries a forward marker."""
    subject = (value or "").strip()
    return subject if _FORWARD_PREFIX_RE.match(subject) else f"Fwd: {subject}".strip()


def _dedupe_categories(values: list[str]) -> list[str]:
    """Trim and drop case-insensitive duplicates, keeping the first spelling seen."""
    result: list[str] = []
    seen: set[str] = set()
    for value in values:
        name = value.strip()
        key = name.casefold()
        if name and key not in seen:
            seen.add(key)
            result.append(name)
    return result


#: Same markers as above, but matching a whole run of them, so "Re: FW: X"
#: normalises to "X" for thread grouping.
_SUBJECT_PREFIX_RE = re.compile(
    r"^\s*(?:(?:re|fw|fwd|ответ|отв|пересл)\s*(?:\[\d+\])?\s*:\s*)+",
    re.IGNORECASE,
)


def normalize_subject(value: str | None) -> str:
    """Strip reply/forward prefixes so one conversation reads as one subject."""
    return _SUBJECT_PREFIX_RE.sub("", value or "").strip()


class EmailOperationsMixin(BaseEWSBackend):
    def _to_email_summary(self, item: Any, *, preview: str = "") -> EmailSummary:
        return EmailSummary(
            id=item.id,
            subject=item.subject or "",
            **{
                "from": self._email_address(
                    getattr(item, "author", None) or getattr(item, "sender", None)
                )
            },
            date=getattr(item, "datetime_received", None)
            or getattr(item, "datetime_sent", None)
            or getattr(item, "datetime_created", None)
            or datetime.now(UTC),
            is_read=bool(getattr(item, "is_read", False)),
            has_attachments=bool(getattr(item, "has_attachments", False)),
            preview=preview,
            importance=self._normalize_importance(getattr(item, "importance", None)),
            categories=list(getattr(item, "categories", None) or []),
            conversation_id=getattr(getattr(item, "conversation_id", None), "id", None),
            recipient_role=(
                "to"
                if getattr(item, "to_me", None)
                else "cc"
                if getattr(item, "cc_me", None)
                else None
            ),
        )

    def _attachment_metadata(self, attachment: Any) -> Attachment:
        return Attachment(
            id=getattr(getattr(attachment, "attachment_id", None), "id", None),
            name=getattr(attachment, "name", "attachment"),
            size=getattr(attachment, "size", None),
            content_type=getattr(attachment, "content_type", None),
            downloadable=not isinstance(attachment, ItemAttachment),
        )

    def _email_body_fields(self, *, unique: bool = False, html: bool = False) -> tuple[str, ...]:
        version = getattr(self.account, "version", None)
        fields = ["body"] if html else []
        if version is None or Message.get_field_by_fieldname("text_body").supports_version(version):
            fields.append("text_body")
        elif not html:
            fields.append("body")
        if unique and (
            version is None
            or Message.get_field_by_fieldname("unique_body").supports_version(version)
        ):
            fields.append("unique_body")
        return tuple(fields)

    def _email_read_fields(
        self, *, unique: bool, html: bool = False, headers: bool = False
    ) -> tuple[str, ...]:
        """The projection for a fetch that ends in _to_email_full."""
        fields = (*_EMAIL_FULL_FIELDS, *self._email_body_fields(unique=unique, html=html))
        return (*fields, "headers") if headers else fields

    def _email_body(self, item: Any, *, unique: bool) -> tuple[str, str | None]:
        if unique and (body := getattr(item, "unique_body", None)):
            if isinstance(body, HTMLBody):
                text = _BodyText.from_html(body)
                if text:
                    return text, str(body)
            else:
                return str(body), None
        text, html = self._extract_message_body(item)
        if html is not None and not getattr(item, "text_body", None):
            text = _BodyText.from_html(html)
        return text, html

    def _to_email_full(
        self,
        item: Any,
        *,
        include_headers: bool = False,
        include_html: bool = True,
        unique_body: bool = False,
        max_body_chars: int | None = None,
        budget: int | None = None,
    ) -> EmailFull:
        text, html = self._email_body(item, unique=unique_body)
        max_chars = max_body_chars or self.settings.email_body_max_chars
        text_limit = max_chars if budget is None else min(max_chars, budget)
        body_text = text[:text_limit]
        html_limit = max_chars if budget is None else min(max_chars, budget - len(body_text))
        body_html = html[:html_limit] if include_html and html is not None else None
        truncated = len(text) > len(body_text) or (
            body_html is not None and html is not None and len(html) > len(body_html)
        )
        return EmailFull(
            **self._to_email_summary(item, preview=body_text[:200]).model_dump(by_alias=True),
            to=self._recipients(getattr(item, "to_recipients", None)),
            cc=self._recipients(getattr(item, "cc_recipients", None)),
            bcc=self._recipients(getattr(item, "bcc_recipients", None)),
            body_text=body_text,
            body_html=body_html,
            attachments=[
                self._attachment_metadata(a) for a in getattr(item, "attachments", None) or []
            ],
            headers=(
                self._headers_to_dict(getattr(item, "headers", None)) if include_headers else {}
            ),
            truncated=truncated,
        )

    def _with_signature(self, body: str, body_type: str, include: bool) -> str:
        """Append the configured signature; html bodies get the html signature only,
        text bodies the text one -- no cross-conversion between the two."""
        if not include:
            return body
        signature = (
            self.settings.signature_html if body_type == "html" else self.settings.signature_text
        )
        if not signature:
            return body
        separator = "<br><br>" if body_type == "html" else "\n\n"
        return f"{body}{separator}{signature}"

    def _make_message(
        self, request: SendEmailRequest | DraftEmailRequest, account: Account | None = None
    ) -> Message:
        attachments = self._read_attachments(request.attachments)
        account = account or self.account
        body = self._outgoing_body(
            request.body, request.body_type, request.mentions, request.include_signature
        )
        reply_to: str | None = getattr(request, "reply_to", None)
        importance: str | None = getattr(request, "importance", None)
        message = Message(
            account=account,
            folder=account.drafts,
            subject=request.subject,
            body=body,
            to_recipients=[self._mailbox(address) for address in request.to],
            cc_recipients=[self._mailbox(address) for address in request.cc],
            bcc_recipients=[self._mailbox(address) for address in request.bcc],
            reply_to=[self._mailbox(reply_to)] if reply_to else None,
            importance=importance.capitalize() if importance else "Normal",
        )
        self._add_recipients(message, [str(m.email) for m in request.mentions], [])
        if request.mentions:
            message.x_mentions = self._mention_header(request.mentions)
        for attachment in attachments:
            message.attach(attachment)
        return message

    @staticmethod
    def _mention_header(mentions: list[Mention]) -> str | None:
        addresses = dict.fromkeys(str(m.email).casefold() for m in mentions)
        return ",".join(addresses) or None

    def _outgoing_body(
        self, body: str, body_type: str, mentions: list[Mention], include_signature: bool
    ) -> str | HTMLBody:
        text, kind = render_mentions(body, body_type, mentions)
        text = self._with_signature(text, kind, include_signature)
        return HTMLBody(text) if kind == "html" else text

    def _add_recipients(self, item: Any, to: list[str], cc: list[str]) -> list[str]:
        # Mentions must actually receive the message; never move an existing CC
        # recipient to To, or create duplicates (including case-only variants).
        seen = {
            (getattr(m, "email_address", None) or "").casefold()
            for field in ("to_recipients", "cc_recipients")
            for m in getattr(item, field, None) or []
        }
        changed = []
        for field, addresses in (("to_recipients", to), ("cc_recipients", cc)):
            recipients = list(getattr(item, field, None) or [])
            for address in addresses:
                if address.casefold() not in seen:
                    recipients.append(self._mailbox(address))
                    seen.add(address.casefold())
                    if field not in changed:
                        changed.append(field)
            if field in changed:
                setattr(item, field, recipients)
        return changed

    def _confine(self, paths: list[Path], field: str) -> tuple[Path, list[tuple[Path, Path]]]:
        """Place paths under EXCHANGE_ATTACHMENT_ROOT: (resolved root, [(as named, relative)]).

        Every local file access is refused without a root. A relative path means
        relative to the root -- never to the server's working directory. Symlinks are
        resolved here only to judge confinement: the opens that follow walk the
        resolved path and refuse symlinks outright (see _open_beneath).
        """
        root = self.settings.attachment_root
        if root is None:
            raise _invalid_paths(
                field,
                f"{field} requires EXCHANGE_ATTACHMENT_ROOT to be configured",
                [
                    "EXCHANGE_ATTACHMENT_ROOT is not set: local file access is refused "
                    f"by default: {path}"
                    for path in paths
                ],
            )
        resolved_root = root.resolve()
        confined: list[tuple[Path, Path]] = []
        outside: list[Path] = []
        for path in paths:
            named = root / path  # an absolute path stays as it is
            resolved = named.resolve()
            if resolved.is_relative_to(resolved_root):
                confined.append((named, resolved.relative_to(resolved_root)))
            else:
                outside.append(named)
        if outside:
            raise _invalid_paths(
                field,
                f"one or more {field} paths are outside the configured EXCHANGE_ATTACHMENT_ROOT",
                [f"path outside EXCHANGE_ATTACHMENT_ROOT: {path}" for path in outside],
            )
        return resolved_root, confined

    def _read_attachments(
        self, paths: list[Path], field: str = "attachments"
    ) -> list[FileAttachment]:
        """Validate local files and read them into attachments, before any is attached.

        The single gate for every local file a message picks up. Nothing gets attached
        until every file has passed, so a rejected set never leaves a half-attached
        item behind. Count and confinement are judged on paths, before any file is
        opened; the rest is judged on the opened descriptors, so a file swapped for a
        FIFO, a device or a symlink, or grown after the path checks, is still caught.
        """
        if not paths:
            return []
        settings = self.settings
        if len(paths) > settings.attachment_max_count:
            raise _invalid_paths(
                field,
                "too many attachments",
                [
                    f"{len(paths)} attachments exceed "
                    f"EXCHANGE_ATTACHMENT_MAX_COUNT={settings.attachment_max_count}"
                ],
            )
        resolved_root, confined = self._confine(paths, field)
        max_size = settings.attachment_max_size_mb * 1024 * 1024
        max_total = settings.attachment_max_total_size_mb * 1024 * 1024
        size_limit = f"EXCHANGE_ATTACHMENT_MAX_SIZE_MB={settings.attachment_max_size_mb}"
        total_limit = (
            f"EXCHANGE_ATTACHMENT_MAX_TOTAL_SIZE_MB={settings.attachment_max_total_size_mb}"
        )
        opened: list[tuple[Path, Path, int]] = []
        try:
            missing: list[Path] = []
            for named, relative in confined:
                try:
                    fd = _open_beneath(resolved_root, relative, _SOURCE_FILE_FLAGS)
                except FileNotFoundError:
                    missing.append(named)
                    continue
                except OSError as exc:
                    raise _invalid_paths(
                        field,
                        "one or more attachments could not be opened",
                        [f"cannot open {named}: {exc.strerror}"],
                    ) from exc
                opened.append((named, relative, fd))
            if missing:
                raise _invalid_paths(
                    field,
                    "one or more attachments do not exist",
                    [f"missing file: {path}" for path in missing],
                )

            stats = [(named, os.fstat(fd)) for named, _, fd in opened]
            not_regular = [named for named, info in stats if not stat.S_ISREG(info.st_mode)]
            if not_regular:
                raise _invalid_paths(
                    field,
                    "one or more attachments are not regular files",
                    [f"not a regular file: {path}" for path in not_regular],
                )
            oversized = [(named, info.st_size) for named, info in stats if info.st_size > max_size]
            if oversized:
                raise _invalid_paths(
                    field,
                    "one or more attachments exceed the configured size limit",
                    [
                        f"file exceeds {size_limit}: {path} ({size} bytes)"
                        for path, size in oversized
                    ],
                )
            total = sum(info.st_size for _, info in stats)
            if total > max_total:
                raise _invalid_paths(
                    field,
                    "total attachment size exceeds the configured limit",
                    [f"combined size {total} bytes exceeds {total_limit}"],
                )

            attachments: list[FileAttachment] = []
            total = 0
            for named, relative, fd in opened:
                # Bounded: a file grown since fstat cannot be read unboundedly. The
                # finally below owns every descriptor, hence closefd=False.
                with open(fd, "rb", closefd=False) as handle:
                    content = handle.read(max_size + 1)
                if len(content) > max_size:
                    raise _invalid_paths(
                        field,
                        "one or more attachments exceed the configured size limit",
                        [f"file exceeds {size_limit}: {named} (more than {max_size} bytes)"],
                    )
                total += len(content)
                if total > max_total:
                    raise _invalid_paths(
                        field,
                        "total attachment size exceeds the configured limit",
                        [f"combined size exceeds {total_limit}"],
                    )
                attachments.append(FileAttachment(name=relative.name, content=content))
            return attachments
        finally:
            for _, _, fd in opened:
                os.close(fd)

    def _folder_infos(
        self, folders: Iterable[Folder], depth: int, name: str | None
    ) -> list[FolderInfo]:
        result = []
        for folder in folders:
            children = self._folder_infos(folder.children, depth - 1, name) if depth > 0 else []
            if name is None:
                result.append(self._to_folder_info(folder, children))
            else:
                if (folder.name or "").casefold() == name:
                    result.append(self._to_folder_info(folder, []))
                result.extend(children)
        return result

    def _to_folder_info(self, folder: Folder, children: list[FolderInfo]) -> FolderInfo:
        return FolderInfo(
            id=getattr(folder, "id", None),
            name=folder.name,
            path=self._folder_path(folder),
            unread_count=getattr(folder, "unread_count", 0) or 0,
            total_count=getattr(folder, "total_count", 0) or 0,
            children=children,
        )

    def _folder_path(self, folder: Folder) -> str:
        parts = []
        current = folder
        while current is not None and getattr(current, "name", None):
            parts.append(current.name)
            current = getattr(current, "parent", None)
        return "/".join(reversed(parts))

    def _sanitize_attachment_filename(self, name: str | None) -> str:
        candidate = Path((name or "attachment.bin").replace("\\", "/")).name.strip()
        if not candidate or candidate in {".", ".."}:
            candidate = "attachment.bin"
        return candidate

    def _create_new_file(self, path: Path, *, directory_fd: int | None = None) -> tuple[int, Path]:
        """Atomically create a new regular file at path, refusing to follow symlinks.

        Replaces a `path.exists()` check followed by a later `open("wb")`: a symlink
        planted at that name -- pointing at a file that doesn't exist yet -- passes
        `exists()` as False, so the later open would silently follow it and write
        outside EXCHANGE_ATTACHMENT_ROOT. O_EXCL alone already rejects a path that
        names an existing symlink (dangling or not) as EEXIST; O_NOFOLLOW is a
        defense-in-depth backstop against platform differences in that behavior.
        """
        stem = path.stem
        suffix = path.suffix
        candidate = path
        index = 0
        while True:
            try:
                fd = os.open(
                    candidate.name if directory_fd is not None else candidate,
                    os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_NOFOLLOW", 0),
                    0o600,
                    dir_fd=directory_fd,
                )
                return fd, candidate
            except OSError as exc:
                if exc.errno not in (errno.EEXIST, errno.ELOOP):
                    raise
                index += 1
                candidate = path.with_name(f"{stem}-{index}{suffix}")

    def get_emails(self, request: GetEmailsRequest) -> GetEmailsResult:
        fields = self._email_read_fields(
            unique=request.unique_body,
            html=request.include_html,
            headers=request.include_headers,
        )

        batch = GetEmailsResult()
        budget = _EMAIL_BATCH_BODY_BUDGET
        with self._ews_errors():
            results = self.account.fetch(
                ids=[ItemId(id=item_id, changekey=None) for item_id in request.ids],
                only_fields=fields,
            )
            for item_id in request.ids:
                item = next(results, None)
                if isinstance(item, _MAIL_ITEM_TYPES):
                    email = self._to_email_full(
                        item,
                        include_headers=request.include_headers,
                        include_html=request.include_html,
                        unique_body=request.unique_body,
                        max_body_chars=request.max_body_chars,
                        budget=budget,
                    )
                    budget -= len(email.body_text) + len(email.body_html or "")
                    batch.emails.append(email)
                else:
                    error = (
                        self._map_exception(item, item_id=item_id)
                        if isinstance(item, Exception)
                        else NotFoundError(item_id)
                    )
                    batch.failed.append(
                        BulkItemFailure(id=item_id, error=error.code, message=error.message)
                    )
        return batch

    #: Standard EWS folder class for mail folders; excludes calendar/contacts/tasks
    #: folders when a search walks the whole mailbox.
    _MAIL_FOLDER_CLASS = "IPF.Note"

    def get_thread(self, request: GetThreadRequest) -> Thread:
        conversation_id = request.conversation_id
        subject: str | None = None
        anchor: Any = None
        if request.id:
            anchor = self._fetch_item(
                request.id,
                expected_type=_MAIL_ITEM_TYPES,
                only_fields=self._email_read_fields(unique=True),
            )
            conversation_id = getattr(getattr(anchor, "conversation_id", None), "id", None)
            subject = anchor.subject or ""

        collected: dict[str, Any] = {}
        if anchor is not None and getattr(anchor, "id", None):
            # The anchor may sit in a folder outside `folders`; an empty thread for
            # a message we are holding would be a wrong answer, not a partial one.
            collected[anchor.id] = anchor
        for name in request.folders:
            folder = self._resolve_folder(name)
            for item in self._thread_items(folder, conversation_id, subject, request.limit):
                item_id = getattr(item, "id", None)
                # The same message surfaces twice when folders overlap.
                if item_id and item_id not in collected:
                    collected[item_id] = item

        found = sorted(collected.values(), key=self._received_at)
        truncated = len(found) > request.limit
        selected = found[-request.limit :]
        # Each reply quotes the ones before it, so full bodies grow quadratically
        # with the thread; the thread itself already carries that history. Only
        # each message's new text is returned, as text, under the same batch
        # budget get_emails uses. The budget is spent newest first: when it runs
        # out, the oldest bodies give way -- the same end `limit` cuts from.
        budget = _EMAIL_BATCH_BODY_BUDGET
        messages: list[EmailFull] = []
        for item in reversed(self._fetch_thread_bodies(selected, anchor)):
            email = self._to_email_full(item, include_html=False, unique_body=True, budget=budget)
            budget -= len(email.body_text)
            messages.append(email)
        messages.reverse()
        return Thread(
            conversation_id=conversation_id,
            subject=normalize_subject(subject or (messages[0].subject if messages else "")),
            message_count=len(messages),
            messages=messages,
            truncated=truncated,
        )

    def _fetch_thread_bodies(self, selected: list[Any], anchor: Any) -> list[Any]:
        """Swap the candidates that survived dedup and the limit for full items.

        _thread_items deliberately fetches thin summaries: get_thread collects up
        to `limit` candidates from *each* folder and then discards everything past
        the overall limit, so fetching bodies up front pulls whole messages across
        the wire only to throw most of them away. Only the survivors are worth a
        body fetch, and all of them come back in one GetItem round trip, projected
        to what get_thread returns. The anchor already came through _fetch_item
        with the same projection and is kept as is.

        A message deleted between the two phases comes back as ErrorItemNotFound;
        it genuinely no longer exists, so it is dropped rather than failing the
        whole thread. Any other error element says nothing about existence and is
        surfaced like every other failure in this module.
        """
        need = [item for item in selected if item is not anchor]
        if not need:
            return selected
        fetched: dict[str, Any] = {}
        with self._ews_errors():
            ids = [ItemId(id=item.id, changekey=None) for item in need]
            fields = list(self._email_read_fields(unique=True))
            for result in self.account.fetch(ids=ids, only_fields=fields):
                if isinstance(result, ErrorItemNotFound):
                    continue
                if isinstance(result, Exception):
                    raise result
                if not isinstance(result, Item) or isinstance(result, _MAIL_ITEM_TYPES):
                    fetched[result.id] = result
        full_items = []
        for item in selected:
            if item is anchor:
                full_items.append(item)
            elif item.id in fetched:
                full_items.append(fetched[item.id])
        return full_items

    def _thread_items(
        self, folder: Folder, conversation_id: str | None, subject: str | None, limit: int
    ) -> list[Any]:
        if conversation_id:
            try:
                qs = folder.filter(conversation_id=ConversationId(id=conversation_id))
                return list(
                    qs.only(*_THREAD_CANDIDATE_FIELDS).order_by("-datetime_received")[:limit]
                )
            except _UNSUPPORTED_RESTRICTION as exc:
                if subject is None:
                    # Nothing to fall back to. Reporting an empty conversation for a
                    # query we could not run would be a wrong answer, not a partial one.
                    raise self._map_exception(exc) from exc
                logger.info(
                    "server does not support restricting on item:ConversationId (%s); "
                    "falling back to a subject match",
                    type(exc).__name__,
                )
            except Exception as exc:
                # Anything else -- throttling, auth, a transient timeout -- says
                # nothing about whether the restriction is supported. Surface it
                # like the rest of the module does instead of quietly returning a
                # lossy thread that hides the real failure.
                raise self._map_exception(exc) from exc

        normalized = normalize_subject(subject)
        if not normalized:
            return []
        with self._ews_errors():
            qs = (
                folder.filter(subject__icontains=normalized)
                .only(*_THREAD_CANDIDATE_FIELDS)
                .order_by("-datetime_received")
            )
            items = list(qs[:limit])
        # icontains also matches subjects that merely embed this one.
        target = normalized.casefold()
        return [item for item in items if normalize_subject(item.subject).casefold() == target]

    def _received_at(self, item: Any) -> datetime:
        return (
            getattr(item, "datetime_received", None)
            or getattr(item, "datetime_sent", None)
            or getattr(item, "datetime_created", None)
            or datetime.now(UTC)
        )

    def search_emails(self, request: SearchEmailsRequest) -> list[EmailSummary]:
        searchable: Folder | FolderCollection
        with self._ews_errors():
            if request.folder.casefold() in {"all", "*"}:
                # walk() reads the folder tree exchangelib cached when it was first
                # loaded; reload it so folders created in Outlook since are searched.
                self.account.root.clear_cache()
                folders = [
                    folder
                    for folder in self.account.root.walk()
                    if getattr(folder, "folder_class", None) == self._MAIL_FOLDER_CLASS
                ]
                if not folders:
                    return []
                searchable = FolderCollection(account=self.account, folders=folders)
            else:
                searchable = self._resolve_folder(request.folder)

            if request.aqs:
                items = self._search_items(searchable, Q(request.aqs), request)
            else:
                filters = self._mail_restrictions(request)
                if request.query:
                    subject_or_sender = Q(subject__icontains=request.query) | Q(
                        author__icontains=request.query
                    )
                    try:
                        items = self._search_items(
                            searchable,
                            filters & (subject_or_sender | Q(text_body__icontains=request.query)),
                            request,
                        )
                    except ErrorUnsupportedPathForQuery:
                        logger.info(
                            "this server rejects substring matching on the body; "
                            "searching subject and sender only"
                        )
                        items = self._search_items(searchable, filters & subject_or_sender, request)
                else:
                    items = self._search_items(searchable, filters, request)

            summaries = []
            budget = _EMAIL_PREVIEW_BUDGET
            for item in items:
                limit = min(budget, request.preview_chars)
                preview = self._email_body(item, unique=True)[0][:limit] if limit else ""
                budget -= len(preview)
                summaries.append(self._to_email_summary(item, preview=preview))
        return summaries

    def _mail_restrictions(self, request: SearchEmailsRequest) -> Q:
        filters: dict[str, Any] = {}
        if request.from_address:
            filters["author__iexact"] = str(request.from_address)
        if request.subject:
            filters["subject__icontains"] = request.subject
        if request.since:
            filters["datetime_received__gte"] = datetime.combine(
                request.since, datetime.min.time(), tzinfo=self.account.default_timezone
            )
        if request.before:
            filters["datetime_received__lt"] = datetime.combine(
                request.before + timedelta(days=1),
                datetime.min.time(),
                tzinfo=self.account.default_timezone,
            )
        if request.is_read is not None:
            filters["is_read"] = request.is_read
        elif request.unread_only:
            filters["is_read"] = False
        if request.category is not None:
            filters["categories"] = request.category
        if request.to_name is not None:
            filters["display_to__icontains"] = request.to_name
        if request.importance is not None:
            filters["importance"] = request.importance.capitalize()
        if request.flag_status is not None and request.flag_status != "none":
            filters["flag_status"] = _FLAG_STATUS[request.flag_status]
        if request.has_attachments is not None:
            filters["has_attachments"] = request.has_attachments
        if request.recipient_role == "to":
            filters["to_me"] = True
        elif request.recipient_role == "cc":
            filters["cc_me"] = True
        restriction = Q(**filters)
        if request.recipient_role == "cc":
            restriction &= Q(Q(to_me=True), conn_type=Q.NOT)
        if request.flag_status == "none":
            restriction &= Q(Q(flag_status__in=[1, 2]), conn_type=Q.NOT)
        return restriction

    def _search_items(
        self, searchable: Folder | FolderCollection, query: Q, request: SearchEmailsRequest
    ) -> list[Any]:
        fields: tuple[str, ...] = _EMAIL_SUMMARY_FIELDS
        if request.preview_chars:
            fields += self._email_body_fields(unique=True)
        qs = searchable.all() if query.is_empty() else searchable.filter(query)
        qs = qs.only(*fields).order_by("-datetime_received")
        return list(qs[request.offset : request.offset + request.limit])

    def send_email(self, request: SendEmailRequest) -> SendResult:
        # A shared mailbox is addressed as its own delegate Account, so both the
        # sender and the Sent Items copy belong to it rather than to the service account.
        account = (
            self._account_for(str(request.from_mailbox)) if request.from_mailbox else self.account
        )
        message = self._make_message(request, account)
        # _make_message leaves the copy folder as Drafts; send_and_save() saves the
        # sent copy into self.folder, so point it at Sent instead -- otherwise the
        # message is delivered but its copy lands in Drafts.
        message.folder = account.sent
        with self._ews_errors():
            message.send_and_save()
            # send_and_save() doesn't hand back the id of the sent-and-saved copy.
            return SendResult(
                id=message.id or None,
                status="submitted",
                sent_copy_mailbox=str(request.from_mailbox) if request.from_mailbox else None,
            )

    def reply_email(self, request: ReplyEmailRequest) -> SendResult:
        with self._ews_errors(item_id=request.id):
            if request.mentions:
                draft = self.create_reply_draft(
                    CreateReplyDraftRequest.model_validate(request.model_dump())
                )
                return self.send_draft(SendDraftRequest(id=draft.id))
            attachments = self._read_attachments(request.attachments)
            response = self._reply_response(request)
            return self._send_response_object(response, attachments)

    def _reply_response(self, request: ReplyEmailRequest) -> Any:
        # exchangelib only implements create_reply and create_reply_all on Message.
        item = self._fetch_item(request.id, expected_type=Message)
        body = self._outgoing_body(
            request.body, request.body_type, request.mentions, request.include_signature
        )
        response = (
            item.create_reply_all(subject=reply_subject(item.subject), body=body)
            if request.reply_all
            else item.create_reply(subject=reply_subject(item.subject), body=body)
        )
        self._add_recipients(
            response,
            [str(a) for a in request.additional_to] + [str(m.email) for m in request.mentions],
            [str(a) for a in request.additional_cc],
        )
        return response

    def create_reply_draft(self, request: CreateReplyDraftRequest) -> ActionResult:
        attachments = self._read_attachments(request.attachments)
        with self._ews_errors(item_id=request.id):
            response = self._reply_response(request)
            draft = response.save(self.account.drafts)
            if attachments or request.mentions:
                message = self._fetch_item(
                    draft.id, folder=self.account.drafts, expected_type=Message
                )
                if request.mentions:
                    message.x_mentions = self._mention_header(request.mentions)
                    message.save(update_fields=["x_mentions"])
                for attachment in attachments:
                    message.attach(attachment)
            return ActionResult(id=draft.id, status="draft")

    def forward_email(self, request: ForwardEmailRequest) -> SendResult:
        attachments = self._read_attachments(request.attachments)
        item = self._fetch_item(request.id, expected_type=_MAIL_ITEM_TYPES)
        with self._ews_errors(item_id=request.id):
            response = item.create_forward(
                subject=forward_subject(item.subject),
                body=self._with_signature(request.comment or "", "text", request.include_signature),
                to_recipients=[self._mailbox(address) for address in request.to],
            )
            return self._send_response_object(response, attachments)

    def _send_response_object(self, response: Any, attachments: list[FileAttachment]) -> SendResult:
        # create_reply/create_reply_all/create_forward response objects have no attachments
        # field of their own, so attachments require saving as a draft first, then attaching.
        # Neither path hands back the sent-copy ID. Report submission only; use
        # create_reply_draft + send_draft when the caller needs confirmation.
        if not attachments:
            response.send()
            return SendResult(id=None, status="submitted")
        draft = response.save(self.account.drafts)
        message = self._fetch_item(draft.id, folder=self.account.drafts, expected_type=Message)
        for attachment in attachments:
            message.attach(attachment)
        message.send(copy_to_folder=self.account.sent)
        return SendResult(id=None, status="submitted")

    def _mark_one(self, item_id: str, request: BulkMarkEmailsRequest) -> None:
        item = self._fetch_item(item_id, expected_type=_MAIL_ITEM_TYPES)
        save_fields: list[str] = []
        if request.read is not None:
            item.is_read = request.read
            save_fields.append("is_read")
        if request.importance is not None:
            item.importance = request.importance.capitalize()
            save_fields.append("importance")
        flag = request.flag
        if flag is None and (
            request.flag_start_date is not None or request.flag_due_date is not None
        ):
            # Outlook renders nothing for a due date on an unflagged message, so
            # dates alone mean "flag it, due then".
            flag = "flagged"
        if flag is not None:
            item.flag_status = _FLAG_STATUS[flag]
            save_fields.append("flag_status")
        if request.flag_start_date is not None:
            item.flag_start_date = self._to_ews_datetime(request.flag_start_date)
            save_fields.append("flag_start_date")
        if request.flag_due_date is not None:
            item.flag_due_date = self._to_ews_datetime(request.flag_due_date)
            save_fields.append("flag_due_date")
        if save_fields:
            with self._ews_errors(item_id=item_id):
                item.save(update_fields=save_fields)

    def _bulk_result(
        self,
        ids: list[str],
        results: list[Any],
        *,
        not_found_is_success: bool = False,
    ) -> BulkResult:
        if len(results) != len(ids):
            # Moving/copying into a public folder or another mailbox returns no
            # per-item ids at all; pad so every input id still gets a verdict.
            results = list(results) + [None] * (len(ids) - len(results))
        succeeded: list[BulkItemResult] = []
        failed: list[BulkItemFailure] = []
        for item_id, result in zip(ids, results, strict=False):
            # Some Exchange versions successfully delete meeting-response items
            # but still return ErrorItemNotFound for them. Delete is idempotent,
            # so an already-absent item has reached the requested final state.
            if not_found_is_success and isinstance(result, ErrorItemNotFound):
                succeeded.append(BulkItemResult(id=item_id))
                continue
            if isinstance(result, Exception):
                mapped = self._map_exception(result, item_id=item_id)
                failed.append(
                    BulkItemFailure(id=item_id, error=mapped.code, message=mapped.message)
                )
            else:
                new_id = result[0] if isinstance(result, tuple) else None
                succeeded.append(BulkItemResult(id=item_id, new_id=new_id))
        return BulkResult(succeeded=succeeded, failed=failed)

    def move_emails(self, request: BulkMoveEmailsRequest) -> BulkResult:
        destination = self._resolve_folder(request.folder)
        ids = [(item_id, None) for item_id in request.ids]
        with self._ews_errors():
            results = self.account.bulk_move(ids=ids, to_folder=destination)
        return self._bulk_result(request.ids, results)

    def copy_emails(self, request: BulkMoveEmailsRequest) -> BulkResult:
        destination = self._resolve_folder(request.folder)
        ids = [(item_id, None) for item_id in request.ids]
        with self._ews_errors():
            results = self.account.bulk_copy(ids=ids, to_folder=destination)
        return self._bulk_result(request.ids, results)

    def delete_emails(self, request: BulkDeleteEmailsRequest) -> BulkResult:
        delete_type = HARD_DELETE if request.hard_delete else MOVE_TO_DELETED_ITEMS
        ids = [(item_id, None) for item_id in request.ids]
        with self._ews_errors():
            results = self.account.bulk_delete(ids=ids, delete_type=delete_type)
        return self._bulk_result(request.ids, results, not_found_is_success=True)

    def mark_emails(self, request: BulkMarkEmailsRequest) -> BulkResult:
        return self._bulk(request.ids, lambda item_id: self._mark_one(item_id, request))

    def categorize_emails(self, request: BulkCategorizeEmailsRequest) -> BulkResult:
        return self._bulk(request.ids, lambda item_id: self._categorize_one(item_id, request))

    def _categorize_one(self, item_id: str, request: BulkCategorizeEmailsRequest) -> None:
        item = self._fetch_item(item_id, expected_type=_MAIL_ITEM_TYPES)
        current = list(getattr(item, "categories", None) or [])
        if request.mode == "set":
            updated = _dedupe_categories(request.categories)
        elif request.mode == "add":
            updated = _dedupe_categories([*current, *request.categories])
        else:
            removed = {name.strip().casefold() for name in request.categories}
            updated = [name for name in current if name.strip().casefold() not in removed]
        if updated != current:
            # Exchange clears the property on None; an empty list is not the same thing.
            item.categories = updated or None
            with self._ews_errors(item_id=item_id):
                item.save(update_fields=["categories"])

    #: Outlook's 25 preset category colours, by the index stored in the
    #: CategoryList XML. -1 (or anything unknown) means "no colour".
    _CATEGORY_COLORS = (
        "red",
        "orange",
        "peach",
        "yellow",
        "green",
        "teal",
        "olive",
        "blue",
        "purple",
        "maroon",
        "steel",
        "dark_steel",
        "gray",
        "dark_gray",
        "black",
        "dark_red",
        "dark_orange",
        "brown",
        "dark_yellow",
        "dark_green",
        "dark_teal",
        "dark_olive",
        "dark_blue",
        "dark_purple",
        "dark_maroon",
    )

    def _master_category_list(self) -> list[CategoryUsage] | None:
        """Read the mailbox master category list, or None when it does not exist.

        Outlook stores it as the "CategoryList" user configuration on the
        Calendar folder -- an XML document, not a folder of items. This is the
        list the Outlook UI shows, including categories that are defined but not
        currently applied to any message.
        """
        import xml.etree.ElementTree as ET

        try:
            config = self.account.calendar.get_user_configuration(name="CategoryList")
        except ErrorItemNotFound:
            return None
        except Exception as exc:
            raise self._map_exception(exc) from exc
        xml_data = getattr(config, "xml_data", None)
        if not xml_data:
            return None
        try:
            root = ET.fromstring(xml_data)
        except ET.ParseError:
            logger.warning("CategoryList user configuration holds unparseable XML; ignoring it")
            return None
        namespace = root.tag.partition("}")[0].lstrip("{") if "}" in root.tag else ""
        tag = f"{{{namespace}}}category" if namespace else "category"
        result = []
        for category in root.iter(tag):
            name = (category.get("name") or "").strip()
            if not name:
                continue
            try:
                color_index = int(category.get("color", "-1"))
            except ValueError:
                color_index = -1
            color = (
                self._CATEGORY_COLORS[color_index]
                if 0 <= color_index < len(self._CATEGORY_COLORS)
                else None
            )
            try:
                count = max(0, int(category.get("usageCount", "0")))
            except ValueError:
                count = 0
            result.append(CategoryUsage(name=name, count=count, color=color))
        return result or None

    def list_categories(self, request: ListCategoriesRequest) -> list[CategoryUsage]:
        master = self._master_category_list()
        if master is not None:
            return sorted(master, key=lambda usage: (-usage.count, usage.name.casefold()))
        # No master list on this mailbox -- fall back to counting what the most
        # recent messages actually carry. Colours are unknown on this path.
        counts: Counter[str] = Counter()
        labels: dict[str, str] = {}
        for name in request.folders:
            folder = self._resolve_folder(name)
            qs = folder.all().only("categories", "datetime_received")
            with self._ews_errors():
                items = list(qs.order_by("-datetime_received")[: request.limit])
            for item in items:
                for category in getattr(item, "categories", None) or []:
                    label = category.strip()
                    if not label:
                        continue
                    key = label.casefold()
                    labels.setdefault(key, label)
                    counts[key] += 1
        return [CategoryUsage(name=labels[key], count=count) for key, count in counts.most_common()]

    def list_folders(self, request: ListFoldersRequest) -> list[FolderInfo]:
        name = request.name.casefold() if request.name is not None else None
        # exchangelib serves the folder tree, unread/total counts included, from a
        # cache loaded once per Account; a listing is asked for the current state.
        # A delegate without mailbox-root access has no tree to drop.
        with self._ews_errors(), contextlib.suppress(ErrorAccessDenied):
            self.account.root.clear_cache()
        with self._ews_errors():
            folder = self._resolve_folder(request.parent)
            if request.depth == 0:
                # Well-known folders (account.inbox & co.) are cached on the Account
                # itself, outside the tree, so clearing the tree does not reach them.
                folder.refresh()
                return self._folder_infos([folder], 0, name)
            return self._folder_infos(folder.children, request.depth - 1, name)

    def create_folder(self, request: CreateFolderRequest) -> ActionResult:
        parent = self._resolve_folder(request.parent)
        with self._ews_errors():
            # Delegate lookups can use an unresolved root for parsing, but
            # save() needs the hierarchy to update its cache after CreateFolder.
            if parent.root.id is None:
                raise PermissionDeniedError(
                    "creating a folder requires access to the mailbox hierarchy"
                )
            folder = Folder(parent=parent, name=request.name)
            folder.save()
            return ActionResult(
                id=getattr(folder, "id", ""), status="created", path=self._folder_path(folder)
            )

    def _ensure_not_distinguished(self, folder: Folder, *, action: str) -> None:
        # GetFolder by ID can omit DistinguishedFolderId. The hierarchy retains
        # it by ID, whereas the parsed folder class may just reflect its name.
        if not folder.is_distinguished:
            with self._ews_errors(item_id=folder.id):
                cached = self.account.root.get_folder(folder)
            if cached is None or not cached.is_distinguished:
                return
        raise APIError(
            "validation_error",
            f"cannot {action} a distinguished folder (e.g. Inbox, Sent Items, Calendar)",
            details=[{"field": "folder", "reason": "folder is distinguished"}],
        )

    def rename_folder(self, request: RenameFolderRequest) -> ActionResult:
        folder = self._resolve_folder(request.folder)
        self._ensure_not_distinguished(folder, action="rename")
        folder.name = request.name
        with self._ews_errors():
            folder.save(update_fields=["name"])
            return ActionResult(
                id=getattr(folder, "id", ""), status="renamed", path=self._folder_path(folder)
            )

    def delete_folder(self, request: DeleteFolderRequest) -> ActionResult:
        folder = self._resolve_folder(request.folder)
        self._ensure_not_distinguished(folder, action="delete")
        folder_id = getattr(folder, "id", "")
        with self._ews_errors():
            folder.delete(delete_type=HARD_DELETE if request.hard_delete else MOVE_TO_DELETED_ITEMS)
            return ActionResult(id=folder_id, status="deleted")

    def create_draft(self, request: DraftEmailRequest) -> ActionResult:
        message = self._make_message(request)
        with self._ews_errors():
            message.save()
            return ActionResult(id=message.id or "", status="draft")

    def update_draft(self, request: UpdateDraftRequest) -> ActionResult:
        # Read the replacement set before touching the draft: a rejected file must not
        # cost the draft the attachments it already has.
        attachments = self._read_attachments(request.attachments or [])
        item = self._fetch_item(request.id, folder=self.account.drafts, expected_type=Message)
        updated_fields: list[str] = []
        save_fields: list[str] = []
        # A field name in `fields_set` means the caller explicitly included it in the
        # request (even as an empty list) -- an omitted field is left untouched. Mirrors
        # the fields_set handling in update_contact/update_event.
        fields_set = request.model_fields_set
        field_map = {
            "to": "to_recipients",
            "subject": "subject",
            "body": "body",
            "cc": "cc_recipients",
            "bcc": "bcc_recipients",
        }
        for request_field, item_field in field_map.items():
            if request_field not in fields_set:
                continue
            value = getattr(request, request_field)
            if request_field == "body" and value is not None:
                value = self._outgoing_body(value, request.body_type, request.mentions, False)
            elif request_field in ("to", "cc", "bcc"):
                value = [self._mailbox(address) for address in value or []]
            setattr(item, item_field, value)
            updated_fields.append(request_field)
            save_fields.append(item_field)
        with self._ews_errors(item_id=request.id):
            if "body" in fields_set and (request.mentions or getattr(item, "x_mentions", None)):
                # A replacement body must not leave a stale notification header.
                item.x_mentions = self._mention_header(request.mentions)
                save_fields.append("x_mentions")
            for field in self._add_recipients(item, [str(m.email) for m in request.mentions], []):
                if field not in save_fields:
                    save_fields.append(field)
                    updated_fields.append("to" if field == "to_recipients" else "cc")
            if "attachments" in fields_set:
                item.detach(list(item.attachments))
                for attachment in attachments:
                    item.attach(attachment)
                updated_fields.append("attachments")
            if save_fields:
                item.save(update_fields=save_fields)
            return ActionResult(id=request.id, status="updated", updated_fields=updated_fields)

    def send_draft(self, request: SendDraftRequest) -> SendResult:
        item = self._fetch_item(
            request.id,
            folder=self.account.drafts,
            expected_type=Message,
            only_fields=("parent_folder_id", "is_draft"),
        )
        if not item.is_draft:
            raise APIError("validation_error", "the selected item is not an unsent draft")
        submission_id = str(uuid4())
        item.mcp_submission_id = submission_id
        # Save before SendItem. If this fails, no send was attempted.
        with self._ews_errors(item_id=request.id):
            item.save(update_fields=["mcp_submission_id"])
        try:
            item.send(copy_to_folder=self.account.sent)
        except Exception as exc:
            # Never invite a blind retry after a potentially successful SendItem.
            raise APIError(
                "send_outcome_unknown",
                "SendItem failed or its response was lost. Check Sent Items using "
                "submission_id before attempting another send.",
                extra={"submission_id": submission_id, "draft_id": request.id},
            ) from exc
        return self._confirm_submission(submission_id, request.confirmation_timeout_seconds)

    def _confirm_submission(self, submission_id: str, timeout: int) -> SendResult:
        result = SendResult(
            status="submitted",
            submission_id=submission_id,
            sent_copy_mailbox=self.account.primary_smtp_address,
            sent_copy_folder="sentitems",
        )
        if timeout == 0:
            return result
        deadline = time.monotonic() + timeout
        while True:
            try:
                copies = list(
                    self.account.sent.filter(mcp_submission_id=submission_id).only(
                        "is_draft", "datetime_sent"
                    )[:2]
                )
                if len(copies) == 1 and not copies[0].is_draft:
                    result.id = copies[0].id
                    result.datetime_sent = copies[0].datetime_sent
                    result.status = "sent_confirmed"
                    return result
            except Exception:
                # The send already succeeded; a failed read must not look like a
                # failed send (which encourages a duplicate).
                result.warning = "Exchange accepted SendItem, but Sent Items verification failed."
                break
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                result.warning = "Exchange accepted SendItem; its sent copy is not visible yet."
                break
            time.sleep(min(0.5, remaining))
        result.status = "submitted_unconfirmed"
        result.warning += " Do not resend; check Sent Items using submission_id."
        return result

    def add_attachment(self, request: AddAttachmentRequest) -> ActionResult:
        attachments = self._read_attachments([request.path], field="path")
        item = self._fetch_item(request.email_id, expected_type=_MAIL_ITEM_TYPES)
        with self._ews_errors(item_id=request.email_id):
            for attachment in attachments:
                item.attach(attachment)
        return ActionResult(id=request.email_id, status="updated", updated_fields=["attachments"])

    def delete_attachment(self, request: DeleteAttachmentRequest) -> ActionResult:
        item = self._fetch_item(request.email_id, expected_type=_MAIL_ITEM_TYPES)
        for attachment in getattr(item, "attachments", None) or []:
            attachment_id = getattr(getattr(attachment, "attachment_id", None), "id", None)
            if attachment_id == request.attachment_id:
                with self._ews_errors(item_id=request.email_id):
                    item.detach(attachment)
                return ActionResult(
                    id=request.email_id, status="updated", updated_fields=["attachments"]
                )
        raise NotFoundError(request.attachment_id)

    def get_email_mime(self, request: GetEmailMimeRequest) -> EmailMimeResult:
        max_size = self.settings.email_mime_max_size_mb * 1024 * 1024
        metadata = self._fetch_item(
            request.id,
            expected_type=_MAIL_ITEM_TYPES,
            only_fields=("subject", "size"),
        )
        declared_size = getattr(metadata, "size", None)
        if declared_size is not None and declared_size > max_size:
            raise APIError(
                "response_too_large",
                "message MIME content exceeds the configured response limit",
                extra={"size": declared_size, "max_size": max_size},
            )
        # Fetch MIME only after the lightweight item-size preflight. The final
        # decoded-size check below remains authoritative because EWS item:size is
        # not guaranteed to equal the RFC 822 representation byte-for-byte.
        item = self._fetch_item(
            request.id,
            expected_type=_MAIL_ITEM_TYPES,
            only_fields=("subject", "mime_content"),
        )
        with self._ews_errors(item_id=request.id):
            raw = item.mime_content
        if raw is None:
            raise APIError(
                "exchange_error", "exchange did not return MIME content for this message"
            )
        if isinstance(raw, str):
            raw = raw.encode("utf-8")
        if len(raw) > max_size:
            raise APIError(
                "response_too_large",
                "message MIME content exceeds the configured response limit",
                extra={"size": len(raw), "max_size": max_size},
            )
        filename = self._sanitize_attachment_filename(f"{item.subject or 'message'}.eml")
        return EmailMimeResult(
            id=request.id,
            filename=filename,
            size=len(raw),
            mime_base64=base64.b64encode(raw).decode("ascii"),
        )

    def get_attachment(self, request: GetAttachmentRequest) -> AttachmentResult:
        # The destination is validated before Exchange is asked for anything.
        directory = (
            None
            if request.save_path is None
            else self._open_download_directory(Path(request.save_path))
        )
        try:
            return self._download_attachment(request, directory)
        finally:
            if directory is not None:
                os.close(directory[0])

    def _download_attachment(
        self, request: GetAttachmentRequest, directory: tuple[int, Path] | None
    ) -> AttachmentResult:
        item = self._fetch_item(request.email_id, expected_type=_MAIL_ITEM_TYPES)
        attachment = next(
            (
                candidate
                for candidate in getattr(item, "attachments", None) or []
                if getattr(getattr(candidate, "attachment_id", None), "id", None)
                == request.attachment_id
            ),
            None,
        )
        if attachment is None:
            raise NotFoundError(request.attachment_id)
        if isinstance(attachment, ItemAttachment):
            raise APIError(
                "validation_error",
                "attachment is an embedded Exchange item and cannot be downloaded as a file",
            )
        max_size_bytes = self.settings.attachment_max_size_mb * 1024 * 1024
        self._check_attachment_size(getattr(attachment, "size", None), max_size_bytes)
        filename = self._sanitize_attachment_filename(getattr(attachment, "name", None))
        content_type = getattr(attachment, "content_type", None)

        if directory is None:
            # The client may not share this machine's disk (HTTP transports, a
            # container), so the bytes travel in the response itself.
            buffer = io.BytesIO()
            with self._ews_errors(item_id=request.email_id):
                size = self._copy_attachment(attachment, buffer, max_size_bytes)
            return AttachmentResult(
                filename=filename,
                size=size,
                content_type=content_type,
                content_base64=base64.b64encode(buffer.getvalue()).decode("ascii"),
            )

        directory_fd, target_dir = directory
        fd, path = self._create_new_file(target_dir / filename, directory_fd=directory_fd)
        try:
            with self._ews_errors(item_id=request.email_id), os.fdopen(fd, "wb") as dest:
                size = self._copy_attachment(attachment, dest, max_size_bytes)
        except APIError:
            os.unlink(path.name, dir_fd=directory_fd)
            raise
        return AttachmentResult(
            filename=filename, size=size, content_type=content_type, saved_path=str(path)
        )

    def _open_download_directory(self, save_path: Path) -> tuple[int, Path]:
        """Open (creating as needed) the directory get_attachment writes into.

        save_path is confined to EXCHANGE_ATTACHMENT_ROOT like every other local path,
        and walked from the opened root without following symlinks, so a component
        swapped after the confinement check cannot redirect the write.
        """
        resolved_root, [(named, relative)] = self._confine([save_path], "save_path")
        current_fd: int | None = None
        try:
            current_fd = os.open(resolved_root, _DIRECTORY_FLAGS)
            for part in relative.parts:
                with contextlib.suppress(FileExistsError):
                    os.mkdir(part, mode=0o700, dir_fd=current_fd)
                next_fd = os.open(part, _DIRECTORY_FLAGS, dir_fd=current_fd)
                os.close(current_fd)
                current_fd = next_fd
        except OSError as exc:
            if current_fd is not None:
                os.close(current_fd)
            raise _invalid_paths(
                "save_path",
                "save_path is not a usable directory under EXCHANGE_ATTACHMENT_ROOT",
                [f"cannot use {named}: {exc.strerror}"],
            ) from exc
        return current_fd, resolved_root / relative

    def _copy_attachment(self, attachment: Any, dest: BinaryIO, max_size_bytes: int) -> int:
        if not hasattr(attachment, "fp"):
            content = attachment.content
            self._check_attachment_size(len(content), max_size_bytes)
            dest.write(content)
            return len(content)
        # FileAttachment.fp streams the content from the GetAttachment service in
        # chunks instead of buffering the whole thing in memory (as .content does),
        # so an oversized attachment is caught -- and a partial file discarded by
        # the caller -- without ever holding more than the limit in RAM.
        written = 0
        with attachment.fp as source:
            while True:
                chunk = source.read(65536)
                if not chunk:
                    break
                written += len(chunk)
                self._check_attachment_size(written, max_size_bytes)
                dest.write(chunk)
        return written

    def _check_attachment_size(self, size: int | None, max_size_bytes: int) -> None:
        if size is not None and size > max_size_bytes:
            raise APIError(
                "validation_error",
                "attachment exceeds the configured size limit",
                details=[
                    {
                        "field": "attachment_id",
                        "reason": f"attachment size {size} bytes exceeds "
                        f"EXCHANGE_ATTACHMENT_MAX_SIZE_MB={self.settings.attachment_max_size_mb}",
                    }
                ],
            )
