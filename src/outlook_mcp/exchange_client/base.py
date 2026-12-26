from __future__ import annotations

import logging
import re
import threading
import time
from collections import OrderedDict
from collections.abc import Callable, Iterable, Iterator
from contextlib import contextmanager
from datetime import datetime
from typing import Any, Literal
from urllib.parse import urlparse

import requests
from exchangelib import (
    BASIC,
    DELEGATE,
    IMPERSONATION,
    NTLM,
    Account,
    Configuration,
    Credentials,
    EWSTimeZone,
    Folder,
    HTMLBody,
    Mailbox,
)
from exchangelib import version as ews_version
from exchangelib.errors import (
    ErrorAccessDenied,
    ErrorExceededConnectionCount,
    ErrorFolderSavePropertyError,
    ErrorInternalServerTransientError,
    ErrorInvalidId,
    ErrorInvalidIdEmpty,
    ErrorInvalidIdMalformed,
    ErrorInvalidIdMalformedEwsLegacyIdFormat,
    ErrorInvalidIdMonikerTooLong,
    ErrorInvalidIdStoreObjectIdTooLong,
    ErrorInvalidIdXml,
    ErrorIrresolvableConflict,
    ErrorItemNotFound,
    ErrorItemSavePropertyError,
    ErrorNonExistentMailbox,
    ErrorServerBusy,
    ErrorTimeoutExpired,
    ErrorTooManyObjectsOpened,
    EWSError,
    RateLimitError,
    ResponseMessageError,
    TransportError,
    UnauthorizedError,
    UnknownTimeZone,
)
from exchangelib.ewsdatetime import EWSDateTime
from exchangelib.folders import (
    Calendar,
    Contacts,
    DeletedItems,
    Drafts,
    FolderCollection,
    Inbox,
    JunkEmail,
    Root,
    SentItems,
)
from exchangelib.folders.queryset import SHALLOW, SingleFolderQuerySet
from exchangelib.items import Item
from exchangelib.properties import ItemId
from exchangelib.protocol import BaseProtocol, FailFast
from exchangelib.queryset import DoesNotExist
from exchangelib.version import Build, Version

from .. import telemetry
from ..auth import build_auth_context
from ..config import Settings
from ..errors import (
    APIError,
    AuthFailedError,
    ConflictError,
    ExchangeUnavailableError,
    InternalError,
    NotFoundError,
    PermissionDeniedError,
    TimeoutAPIError,
)
from ..models import (
    BulkItemFailure,
    BulkItemResult,
    BulkResult,
    EmailAddress,
    MailboxInfo,
    PingResult,
)

logger = logging.getLogger(__name__)


def _ews_response_hook(response: Any, **kwargs: Any) -> None:
    """Time and count one EWS HTTP request.

    requests measures `elapsed` itself (send to headers-complete), so no clock
    handling here. Only the URL *path* is logged -- never the query string,
    which is where anything sensitive would live. The body is deliberately not
    touched: reading response.content on a streamed download would pull the
    whole attachment into memory. A request that raises before a response
    exists (connection refused, TLS, timeout) never reaches a response hook;
    those failures are already logged when _map_exception surfaces them.
    """
    elapsed_ms = response.elapsed.total_seconds() * 1000
    telemetry.record_request(elapsed_ms)
    logger.debug(
        "ews request path=%s status=%s elapsed_ms=%.0f",
        urlparse(response.url).path,
        response.status_code,
        elapsed_ms,
    )


_GUID_TIMEZONE_RE = re.compile(
    r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
)
#: EXCHANGE_TIMEZONE_FALLBACK, set by BaseEWSBackend.__init__. None until a backend
#: exists, which leaves from_ms_id behaving exactly like exchangelib's own.
_timezone_fallback: str | None = None
_original_from_ms_id = EWSTimeZone.from_ms_id.__func__


def _from_ms_id_with_fallback(cls: type[EWSTimeZone], ms_id: Any) -> EWSTimeZone:
    """EWSTimeZone.from_ms_id that maps an unresolvable GUID timezone id to the fallback.

    from_ms_id is a bare classmethod with no reference back to the account whose
    response is being parsed, so the fallback cannot be passed in; it comes from
    the module-level setting instead (one backend, one Settings per process).
    """
    try:
        return _original_from_ms_id(cls, ms_id)
    except UnknownTimeZone:
        if _timezone_fallback and isinstance(ms_id, str) and _GUID_TIMEZONE_RE.match(ms_id):
            logger.info("Mapping unknown Exchange timezone id to configured fallback")
            return cls(_timezone_fallback)
        raise


EWSTimeZone.from_ms_id = classmethod(_from_ms_id_with_fallback)

#: EWS response codes meaning the id string itself is unusable: not stale, not
#: someone else's -- the caller passed something that was never a valid id
#: (truncated, retyped, invented). Retrying the same value can never succeed.
_MALFORMED_ID_ERRORS = (
    ErrorInvalidId,
    ErrorInvalidIdEmpty,
    ErrorInvalidIdMalformed,
    ErrorInvalidIdMalformedEwsLegacyIdFormat,
    ErrorInvalidIdMonikerTooLong,
    ErrorInvalidIdStoreObjectIdTooLong,
    ErrorInvalidIdXml,
)

#: Well-known names map to the Account attribute and the class for a direct
#: shared-folder query. Looked up one at a time: each attribute is its own
#: GetFolder round trip on first access, and resolving all of them up front made
#: "inbox" cost seven extra requests -- and fail outright on a delegate mailbox
#: where any one of those folders is not shared.
_BUILTIN_FOLDERS = {
    "inbox": ("inbox", Inbox),
    "sent": ("sent", SentItems),
    "sentitems": ("sent", SentItems),
    "drafts": ("drafts", Drafts),
    "deleted": ("trash", DeletedItems),
    "deleteditems": ("trash", DeletedItems),
    "trash": ("trash", DeletedItems),
    "junk": ("junk", JunkEmail),
    "junkemail": ("junk", JunkEmail),
    "calendar": ("calendar", Calendar),
    "contacts": ("contacts", Contacts),
}


def _builtin_key(name: str) -> str:
    """Normalize a folder name for _BUILTIN_FOLDERS.

    Models often pass the English display names ("Sent Items", "Junk E-Mail").
    On a mailbox in another language no folder carries that name, so the path
    lookup fails. Spaces, hyphens and underscores are dropped before the lookup.
    """
    return re.sub(r"[\s_-]+", "", name).lower()


class BaseEWSBackend:
    """Shared account/auth/error-mapping infra used by every domain mixin."""

    def __init__(self, settings: Settings) -> None:
        global _timezone_fallback
        _timezone_fallback = settings.exchange_timezone_fallback
        self.settings = settings
        self._account: Account | None = None
        #: Guards the check-then-act below. ToolGateway runs tool bodies in a thread
        #: pool (anyio.to_thread), so with MCP_MAX_CONCURRENCY > 1 an unguarded first
        #: burst of concurrent calls could each see self._account as None and race to
        #: build their own Account/Configuration/protocol, wasting an auth round trip
        #: per racer and leaking every loser's protocol object.
        self._account_lock = threading.Lock()
        self._other_accounts: OrderedDict[str, Account] = OrderedDict()
        self._other_accounts_lock = threading.Lock()

    @property
    def account(self) -> Account:
        if self._account is None:
            with self._account_lock:
                if self._account is None:
                    self._account = self._build_account()
        return self._account

    def _build_account(self) -> Account:
        auth = build_auth_context(self.settings)
        # Always FailFast: exchangelib's own FaultTolerance retries a request until a
        # single backoff step exceeds max_wait, not until total elapsed time does, so
        # a server that keeps answering "busy, retry in N seconds" (N under max_wait)
        # never stops retrying -- max_wait bounds one step, not the operation. Bounded,
        # cumulative retrying lives in ExchangeClient._retry_read instead, and only
        # wraps read-only calls (see exchange_client/facade.py); _map_exception below
        # marks which raw exceptions are safe for that loop to retry on.
        retry_policy = FailFast()
        credentials = Credentials(username=auth.username, password=auth.password)
        auth_type = BASIC if auth.auth_type == "Basic" else NTLM
        service_endpoint = self._normalize_service_endpoint(self.settings.exchange_server)
        config = Configuration(
            service_endpoint=service_endpoint,
            credentials=credentials,
            auth_type=auth_type,
            retry_policy=retry_policy,
            version=self._resolve_configured_version(),
            # One session per concurrent reader plus one for the exclusive
            # writer; without this, exchangelib's default pool size becomes the
            # real concurrency cap and get_session() waits instead of the gate.
            max_connections=self.settings.mcp_max_concurrency + 1,
        )
        access_type = IMPERSONATION if auth.impersonate_as else DELEGATE
        with self._ews_errors():
            account = Account(
                primary_smtp_address=auth.primary_smtp_address,
                config=config,
                autodiscover=False,
                access_type=access_type,
            )
        self._configure_protocol(account.protocol)
        return account

    def _account_for(self, mailbox: str) -> Account:
        """A secondary Account for another mailbox (delegate calendar, shared-mailbox send).

        Reuses the primary account's already-authenticated Configuration (and,
        via exchangelib's own protocol caching, its underlying Protocol/session
        pool) rather than re-authenticating per mailbox. Requires the service
        account to already have delegate or impersonation rights on `mailbox`
        -- this only changes which mailbox is addressed, not what access the
        credentials actually grant.
        """
        key = mailbox.casefold()
        with self._other_accounts_lock:
            cached = self._other_accounts.get(key)
            if cached is not None:
                self._other_accounts.move_to_end(key)
                return cached

            primary = self.account
            auth = build_auth_context(self.settings)
            access_type = IMPERSONATION if auth.impersonate_as else DELEGATE
            with self._ews_errors():
                other = Account(
                    primary_smtp_address=mailbox,
                    config=primary.protocol.config,
                    autodiscover=False,
                    access_type=access_type,
                )
            self._configure_protocol(other.protocol)
            self._other_accounts[key] = other
            # Account objects retain folder hierarchy caches. Keep the convenience
            # cache bounded when callers inspect many delegate mailboxes.
            while len(self._other_accounts) > 32:
                self._other_accounts.popitem(last=False)
            return other

    def _resolve_configured_version(self) -> Version | None:
        """Turn EXCHANGE_VERSION (e.g. "EXCHANGE_2016") into a Configuration(version=...).

        Skipping this made EXCHANGE_VERSION a documented setting that did
        nothing: exchangelib always fell back to autodetecting the server
        version instead. Leaving it unset here preserves that autodetection.
        """
        name = self.settings.exchange_version
        if not name:
            return None
        build = getattr(ews_version, name, None)
        if not isinstance(build, Build):
            raise APIError(
                "validation_error",
                f"unknown EXCHANGE_VERSION: {name!r}",
                details=[
                    {
                        "field": "EXCHANGE_VERSION",
                        "reason": (
                            "must match an exchangelib.version.EXCHANGE_* constant, "
                            "e.g. EXCHANGE_2016"
                        ),
                    }
                ],
            )
        return Version(build=build)

    def _normalize_service_endpoint(self, value: str) -> str:
        # Strip the trailing slash before the suffix check: a URL copied from a
        # browser ends in "Exchange.asmx/", which used to miss the check and get
        # a second "/EWS/Exchange.asmx" appended.
        endpoint = value.strip().rstrip("/")
        if "://" not in endpoint:
            endpoint = f"https://{endpoint}"
        if not endpoint.lower().endswith("/ews/exchange.asmx"):
            endpoint = f"{endpoint}/EWS/Exchange.asmx"
        return endpoint

    def _configure_protocol(self, protocol: BaseProtocol) -> None:
        """Apply timeout, TLS verification and the telemetry hook to a protocol, once.

        Set on the protocol instance, not the shared BaseProtocol class. exchangelib
        caches Protocol by endpoint and credentials, so the delegate Accounts from
        _account_for share the primary's protocol and come through here again:
        re-wrapping raw_session would stack a second hook on every new session.
        Callers hold the backend's account locks, and the primary account is always
        built (and its protocol configured) before any delegate, so the marker check
        needs no lock of its own.
        """
        if getattr(protocol, "_outlook_mcp_configured", False):
            return

        protocol.TIMEOUT = self.settings.exchange_timeout
        verify_ssl = self.settings.exchange_tls_verify
        original_raw_session = protocol.raw_session

        def raw_session_with_verify(
            prefix, oauth2_client=None, oauth2_session_params=None, oauth2_token_endpoint=None
        ):
            session = original_raw_session(
                prefix,
                oauth2_client=oauth2_client,
                oauth2_session_params=oauth2_session_params,
                oauth2_token_endpoint=oauth2_token_endpoint,
            )
            session.verify = verify_ssl
            # Every session the pool ever creates -- including renewals and
            # credential refreshes -- passes through raw_session, so this one
            # hook covers the protocol's whole lifetime.
            session.hooks["response"].append(_ews_response_hook)
            return session

        protocol.raw_session = raw_session_with_verify
        protocol._outlook_mcp_configured = True

        if not verify_ssl:
            logger.warning("SSL certificate verification is disabled for Exchange connections")

    def _resolve_folder(self, value: str | None) -> Folder:
        account = self.account
        if not value or value == "root":
            return account.root
        normalized = value.strip("/").lower()
        if normalized == "archive":
            # "Archive" most commonly means the user's named Archive folder under
            # Top of Information Store, not the separate personal-archive mailbox
            # (``account.archive_root``). Prefer the named folder, fall back to the
            # archive mailbox only when no such folder exists.
            named = self._find_named_folder("Archive")
            if named is not None:
                return named
            try:
                return account.archive_root
            except ResponseMessageError:
                # No archive mailbox configured for this account.
                return account.root
            except Exception as exc:
                raise self._map_exception(exc) from exc

        parts = [segment for segment in value.strip("/").split("/") if segment]
        if not parts:
            return account.root

        # exchangelib keeps the folder tree in memory for the Account's lifetime and
        # only updates it for changes made through this process. Matching the path
        # against that cache costs nothing once it is loaded, so it goes first and a
        # plain name never pays for a GetFolder-by-id that cannot match. Only when
        # neither matches is the cache dropped and the path tried once more, which is
        # what makes folders created or renamed in Outlook since then resolvable.
        try:
            found = self._find_folder_by_path(account, parts)
        except PermissionDeniedError:
            # A delegate without mailbox-root access can still read a shared folder by id.
            if _builtin_key(parts[0]) in _BUILTIN_FOLDERS:
                raise
            by_id = self._get_folder_by_id(value)
            if by_id is None:
                raise
            return by_id
        if found is not None:
            return found
        by_id = self._get_folder_by_id(value)
        if by_id is not None:
            return by_id
        with self._ews_errors():
            account.root.clear_cache()
        found = self._find_folder_by_path(account, parts)
        if found is not None:
            return found
        raise NotFoundError(value)

    def _find_folder_by_path(self, account: Account, parts: list[str]) -> Folder | None:
        # A name or path may start at a well-known folder ("Inbox/Projects") or at
        # the mailbox top level ("Projects"). Neither lives under account.root,
        # whose children are Top of Information Store plus dozens of hidden system
        # folders -- user folders hang off TOIS itself.
        if _builtin_key(parts[0]) in _BUILTIN_FOLDERS:
            found = self._builtin_path(account, parts)
            if found is not None:
                return found

        if parts[0].lower() == "archive":
            named = self._find_named_folder(parts[0])
            if named is not None:
                found = self._walk_child_folders(named, parts[1:])
                if found is not None:
                    return found

        for start in self._tois_candidates():
            found = self._walk_child_folders(start, parts)
            if found is not None:
                return found
        return None

    def _builtin_path(self, account: Account, parts: list[str]) -> Folder | None:
        attr, folder_cls = _BUILTIN_FOLDERS[_builtin_key(parts[0])]
        with self._ews_errors():
            try:
                start = getattr(account, attr)
            except ErrorAccessDenied:
                if len(parts) == 1:
                    raise
                # Account.inbox and peers load the mailbox root first. A delegate
                # may only have FindFolder access under the shared folder itself.
                current = folder_cls(root=Root(account=account))
                # to_id() sets the distinguished ID lazily, changing the hash.
                # FindFolder uses the folder as a dict key before serializing it.
                current.to_id()
                for part in parts[1:]:
                    children = SingleFolderQuerySet(account=account, folder=current).depth(SHALLOW)
                    try:
                        current = children.only(
                            "name", "parent_folder_id", "total_count", "unread_count"
                        ).get(name__iexact=part)
                    except DoesNotExist as exc:
                        raise NotFoundError("/".join(parts)) from exc
                return current
            return start if len(parts) == 1 else self._walk_child_folders(start, parts[1:])

    def _walk_child_folders(self, start: Folder, parts: list[str]) -> Folder | None:
        current = start
        for part in parts:
            try:
                children = current.children
            except Exception:
                return None
            next_folder = next(
                (child for child in children if child.name.lower() == part.lower()),
                None,
            )
            if next_folder is None:
                return None
            current = next_folder
        return current if current is not start else None

    def _find_named_folder(self, name: str) -> Folder | None:
        # Look for a user folder by name under Top of Information Store, then root.
        # Returns None if no such folder exists or TOIS is unavailable.
        for start in self._tois_candidates():
            found = self._walk_child_folders(start, [name])
            if found is not None:
                return found
        return None

    def _tois_candidates(self) -> list[Folder]:
        with self._ews_errors():
            root = self.account.root
        candidates: list[Folder] = []
        try:
            candidates.append(root.tois)
        except Exception:
            logger.debug("Top of Information Store is unavailable; falling back to root")
        candidates.append(root)
        return candidates

    def _get_folder_by_id(self, folder_id: str) -> Folder | None:
        """Resolve a folder by EWS id with a targeted GetFolder call.

        Deliberately avoids account.root.walk(), which recurses through every
        folder in the mailbox and does not scale on accounts with large folder
        trees (see issue #5).
        """
        with self._ews_errors(item_id=folder_id):
            account = self.account
            # Parsing needs a root bound to the account, even for delegates who
            # can read the target folder but cannot fetch the mailbox root.
            try:
                root = account.root
            except ErrorAccessDenied:
                root = Root(account=account)
            folder = Folder(root=root, id=folder_id)
            try:
                resolved = list(FolderCollection(account=account, folders=[folder]).resolve())
            except ResponseMessageError:
                # Only a fault for the candidate id should trigger a path lookup.
                return None
        for item in resolved:
            if item is None or isinstance(item, Exception):
                return None
            return item
        return None

    def _fetch_item(
        self,
        item_id: str,
        folder: Folder | None = None,
        expected_type: type[Item] | tuple[type[Item], ...] | None = None,
        account: Account | None = None,
        only_fields: tuple[str, ...] | None = None,
    ) -> Any:
        """Fetch one item by id.

        ``only_fields`` projects the fetch down to those fields (id and changekey
        always come along). Callers that only invoke a method on the item --
        delete, send, accept -- have no use for the full body and attachment
        metadata a bare GetItem downloads; they pass ("parent_folder_id",), the
        one field the folder re-check below actually reads.
        """
        target_account = account if account is not None else self.account
        fetch_kwargs: dict[str, Any] = {
            "ids": [ItemId(id=item_id, changekey=None)],
            "folder": folder,
        }
        if only_fields is not None:
            fetch_kwargs["only_fields"] = list(only_fields)
        try:
            item = next(target_account.fetch(**fetch_kwargs))
        except StopIteration as exc:
            raise NotFoundError(item_id) from exc
        except Exception as exc:
            raise self._map_exception(exc, item_id=item_id) from exc
        if isinstance(item, Exception):
            raise self._map_exception(item, item_id=item_id)
        # Account.fetch() only uses `folder` to validate `only_fields` against that
        # folder's allowed fields -- it does NOT restrict which item the id resolves
        # to. Any item id in the mailbox fetches successfully regardless of the
        # `folder` passed here, so callers relying on `folder` as a scoping boundary
        # (contacts, calendar events, drafts) need this explicit re-check after the
        # fetch, or a calendar_id/folder argument silently fails to constrain which
        # item gets acted on.
        if (
            isinstance(item, Item)
            and expected_type is not None
            and not isinstance(item, expected_type)
        ):
            raise NotFoundError(item_id)
        if folder is not None and not self._item_in_folder(item, folder):
            raise NotFoundError(item_id)
        return item

    def _item_in_folder(self, item: Any, folder: Folder) -> bool:
        parent_id = getattr(getattr(item, "parent_folder_id", None), "id", None)
        folder_id = getattr(folder, "id", None)
        return parent_id is not None and folder_id is not None and parent_id == folder_id

    def _mailbox(self, address: str) -> Mailbox:
        return Mailbox(email_address=address)

    def _email_address(self, mailbox: Any) -> EmailAddress:
        if mailbox is None:
            return EmailAddress(email="unknown@example.invalid", name=None)
        email = (
            getattr(mailbox, "email_address", None)
            or getattr(mailbox, "email", None)
            or "unknown@example.invalid"
        )
        name = getattr(mailbox, "name", None)
        return EmailAddress(email=email, name=name)

    def _recipients(self, values: Iterable[Any] | None) -> list[EmailAddress]:
        return [self._email_address(value) for value in values or []]

    def _normalize_importance(self, value: Any) -> Literal["low", "normal", "high"]:
        normalized = str(value or "normal").lower()
        if normalized in ("low", "normal", "high"):
            return normalized  # type: ignore[return-value]
        return "normal"

    def _normalize_free_busy_status(
        self, value: Any
    ) -> Literal["free", "tentative", "busy", "oof", "working_elsewhere", "unknown"]:
        # EWS's own choices are Free/Tentative/Busy/OOF/NoData/WorkingElsewhere.
        # Anything we don't recognize is treated as "busy", the same
        # conservative default exchangelib itself uses for new appointments.
        mapping: dict[str, Literal["free", "tentative", "busy", "oof", "working_elsewhere"]] = {
            "free": "free",
            "tentative": "tentative",
            "busy": "busy",
            "oof": "oof",
            "workingelsewhere": "working_elsewhere",
        }
        normalized = str(value or "").lower()
        return mapping.get(normalized, "busy" if normalized != "nodata" else "unknown")

    def _extract_message_body(self, item: Any) -> tuple[str, str | None]:
        text = ""
        html = None
        if getattr(item, "text_body", None):
            text = str(item.text_body)
        elif getattr(item, "body", None):
            text = str(item.body)

        body = getattr(item, "body", None)
        if isinstance(body, HTMLBody):
            html = str(body)
        elif body is not None and "</" in str(body):
            html = str(body)
        return text, html

    #: Defensive bound on a single header's value -- internet headers are normally
    #: well under this, but nothing stops a message from arriving with a pathological
    #: one (e.g. a hostile X-* header) that would otherwise inflate the MCP response.
    _MAX_HEADER_VALUE_LENGTH = 4096

    def _headers_to_dict(self, headers: Any) -> dict[str, str]:
        result: dict[str, str] = {}
        for header in headers or []:
            name = getattr(header, "name", None)
            value = getattr(header, "value", None)
            if name and value is not None:
                result[str(name)] = str(value)[: self._MAX_HEADER_VALUE_LENGTH]
        return result

    def _to_ews_datetime(self, value: datetime, account: Account | None = None) -> EWSDateTime:
        target_account = account or self.account
        if value.tzinfo is None:
            value = value.replace(tzinfo=target_account.default_timezone)
        else:
            value = value.astimezone(target_account.default_timezone)
        if isinstance(value, EWSDateTime):
            return value
        return EWSDateTime.from_datetime(value)

    @contextmanager
    def _ews_errors(self, item_id: str | None = None) -> Iterator[None]:
        """Re-raise anything escaping the block as an APIError (see _map_exception).

        An APIError raised inside the block passes through untouched: wrapping it
        with ``raise err from err`` would make it its own __cause__, a cycle that
        walks of the cause chain never leave.
        """
        try:
            yield
        except APIError:
            raise
        except Exception as exc:
            raise self._map_exception(exc, item_id) from exc

    def _map_exception(self, exc: Exception, item_id: str | None = None) -> APIError:
        mapped = self._classify_exception(exc, item_id)
        # exchangelib raises one exception class per EWS ResponseCode, so the class
        # name *is* the code: it tells the caller what Exchange objected to without
        # echoing the message text, which can carry SOAP, addresses or hostnames.
        # The bare base class carries no code of its own.
        if isinstance(exc, ResponseMessageError) and type(exc) is not ResponseMessageError:
            mapped.extra["exchange_code"] = type(exc).__name__
        return mapped

    def _classify_exception(self, exc: Exception, item_id: str | None) -> APIError:
        if isinstance(exc, APIError):
            return exc
        if isinstance(exc, UnauthorizedError):
            return AuthFailedError()
        if isinstance(exc, ErrorAccessDenied):
            return PermissionDeniedError()
        if isinstance(exc, RateLimitError):
            rate_limit_error = ExchangeUnavailableError(
                "exchange throttling or rate limit encountered"
            )
            rate_limit_error.retryable = True
            return rate_limit_error
        if isinstance(exc, ErrorIrresolvableConflict):
            # The only one of this group that's an actual optimistic-concurrency
            # conflict (item was modified since it was last synced).
            logger.warning("Exchange conflict")
            return ConflictError()
        if isinstance(exc, ErrorTimeoutExpired):
            timeout_error = TimeoutAPIError(self.settings.exchange_timeout)
            timeout_error.retryable = True
            return timeout_error
        if isinstance(
            exc,
            (
                ErrorServerBusy,
                ErrorInternalServerTransientError,
                ErrorTooManyObjectsOpened,
                ErrorExceededConnectionCount,
            ),
        ):
            # FailFast means these surface on the first occurrence instead of being
            # retried internally by exchangelib -- safe for ExchangeClient to retry
            # itself on read-only calls, bounded by a deadline (see facade.py).
            logger.warning("Exchange reported itself busy: %s", type(exc).__name__)
            busy_error = ExchangeUnavailableError("exchange reported itself busy; try again")
            busy_error.retryable = True
            return busy_error
        if isinstance(exc, ErrorItemNotFound):
            if item_id:
                return NotFoundError(item_id)
            logger.warning("Exchange item not found")
            return APIError("not_found", "item was not found")
        if isinstance(exc, _MALFORMED_ID_ERRORS):
            # An input error, not not_found: that code means a well-formed id that
            # no longer resolves (deleted, moved), where listing again and retrying
            # makes sense. Here only fixing the argument does.
            return APIError(
                "validation_error",
                "not a valid Exchange id; pass ids verbatim as a listing or an earlier "
                "result returned them, never shortened or retyped",
                extra={"id": item_id} if item_id else None,
            )
        if isinstance(exc, ErrorNonExistentMailbox):
            return APIError(
                "not_found",
                "mailbox does not exist on this Exchange server; check the mailbox address",
            )
        if isinstance(exc, (ErrorItemSavePropertyError, ErrorFolderSavePropertyError)):
            # An invalid/read-only property in the save request -- not a concurrent-
            # edit conflict, so this must not be reported as ConflictError.
            logger.warning("Exchange save-property error")
            return APIError(
                "exchange_error", "exchange rejected one or more properties in the request"
            )
        # ResponseMessageError subclasses TransportError, so it has to be matched first.
        if isinstance(exc, ResponseMessageError):
            logger.warning("Unmapped Exchange response error: %s", type(exc).__name__)
            return APIError("exchange_error", "exchange rejected the request")
        if isinstance(exc, TimeoutError):
            return TimeoutAPIError(self.settings.exchange_timeout)
        if isinstance(exc, TransportError):
            logger.warning("Exchange transport error: %s", type(exc).__name__)
            return ExchangeUnavailableError("exchange is unavailable")
        if isinstance(exc, (EWSError, requests.RequestException)):
            logger.warning("Unmapped Exchange exception: %s", type(exc).__name__)
            return ExchangeUnavailableError("exchange is unavailable")
        # Not something Exchange or the network reported: a bug here (AttributeError,
        # TypeError, ...) or a local OS error. Calling that "exchange is unavailable"
        # sends the caller retrying and the operator chasing the network, and hides
        # the traceback ToolRegistry logs for internal errors.
        return InternalError()

    def _bulk(self, ids: Iterable[str], action: Callable[[str], Any]) -> BulkResult:
        """Run a single-item action over every id, capturing per-item failures.

        For operations with no native EWS batch equivalent (marking, categorizing,
        responding to invites, ...): Exchange has no transactional multi-item
        guarantee for these anyway, so a failure on one id is reported in `failed`
        instead of aborting ids that would otherwise have succeeded.
        """
        succeeded: list[BulkItemResult] = []
        failed: list[BulkItemFailure] = []
        for item_id in ids:
            try:
                action(item_id)
                succeeded.append(BulkItemResult(id=item_id))
            except APIError as exc:
                failed.append(BulkItemFailure(id=item_id, error=exc.code, message=exc.message))
        return BulkResult(succeeded=succeeded, failed=failed)

    def ping(self) -> PingResult:
        account = self.account
        with self._ews_errors():
            inbox = account.inbox
            # Account caches the Inbox folder object for its whole lifetime, so
            # reading its counts answers from memory after the first call. refresh()
            # is a real GetFolder -- the round trip a connectivity check is for.
            started = time.monotonic()
            inbox.refresh()
            latency_ms = round((time.monotonic() - started) * 1000)
        parsed = urlparse(self.settings.exchange_server)
        version = getattr(getattr(account.protocol, "version", None), "api_version", None)
        return PingResult(
            status="ok",
            server=parsed.netloc or self.settings.exchange_server,
            version=version,
            latency_ms=latency_ms,
        )

    def get_mailbox_info(self) -> MailboxInfo:
        account = self.account
        version = getattr(getattr(account.protocol, "version", None), "api_version", None)
        return MailboxInfo(
            email_address=account.primary_smtp_address,
            display_name=account.fullname or account.primary_smtp_address,
            timezone=str(account.default_timezone),
            exchange_version=version,
        )
