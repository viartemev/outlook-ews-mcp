"""exchangelib caches the folder tree -- and every folder's counts -- for an
Account's lifetime, and this server keeps one Account for the process lifetime.

The fakes below reproduce exactly that caching: the tree is loaded from the
"server" once and served from memory until clear_cache(), and well-known
folders such as account.inbox are separate instances cached on the Account
(threaded_cached_property in exchangelib) that only refresh() updates.
"""

from __future__ import annotations

from types import SimpleNamespace

import pytest
from exchangelib.errors import TransportError

import outlook_mcp.exchange_client.base as exchange_client_base
import outlook_mcp.exchange_client.email as exchange_client_email
from outlook_mcp.errors import APIError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.models import ListFoldersRequest, SearchEmailsRequest


class _Server:
    """What Exchange itself would report on a fresh GetFolder/FindFolder."""

    def __init__(self, **folders: tuple[str, int]) -> None:
        #: folder name -> (folder_class, unread count); all directly under root.
        self.folders = dict(folders)
        self.down = False


class _Folder:
    def __init__(self, server: _Server, name: str) -> None:
        self._server = server
        self.name = name
        self.id = f"id-{name}"
        self.parent = None
        self.children: list[_Folder] = []
        self._load()

    def _load(self) -> None:
        self.folder_class, self.unread_count = self._server.folders[self.name]
        self.total_count = self.unread_count

    def refresh(self) -> _Folder:
        if self._server.down:
            raise TransportError("connection refused")
        self._load()
        return self


class _Root:
    name = None

    def __init__(self, server: _Server) -> None:
        self._server = server
        self._cache: list[_Folder] | None = None

    def clear_cache(self) -> None:
        self._cache = None

    def _tree(self) -> list[_Folder]:
        if self._cache is None:
            self._cache = [_Folder(self._server, name) for name in self._server.folders]
        return self._cache

    @property
    def children(self) -> list[_Folder]:
        return list(self._tree())

    def walk(self) -> list[_Folder]:
        return list(self._tree())


class _IdLookup:
    """GetFolder by id: never matches here, but counts how often it is asked."""

    calls = 0

    def __init__(self, account, folders) -> None:
        type(self).calls += 1

    def resolve(self):
        return iter(())


def _backend(settings, server: _Server) -> EWSExchangeBackend:
    backend = EWSExchangeBackend(settings)
    backend._account = SimpleNamespace(
        root=_Root(server),
        # A separate, Account-cached instance -- as account.inbox is in exchangelib.
        inbox=_Folder(server, "Inbox"),
        calendar=SimpleNamespace(id="id-Calendar"),
        protocol=SimpleNamespace(version=None),
        primary_smtp_address="user@example.com",
    )
    return backend


@pytest.fixture
def server() -> _Server:
    return _Server(
        Inbox=("IPF.Note", 1),
        Projects=("IPF.Note", 1),
        Calendar=("IPF.Appointment", 0),
    )


def test_ping_reaches_exchange_on_every_call(settings, server) -> None:
    backend = _backend(settings, server)
    assert backend.ping_exchange().status == "ok"

    server.down = True

    with pytest.raises(APIError) as excinfo:
        backend.ping_exchange()
    assert excinfo.value.code == "exchange_unavailable"


def test_list_folders_reports_current_unread_counts(settings, server) -> None:
    backend = _backend(settings, server)
    request = ListFoldersRequest(parent="root", depth=1)
    first = {folder.name: folder.unread_count for folder in backend.list_folders(request)}

    server.folders["Projects"] = ("IPF.Note", 5)

    second = {folder.name: folder.unread_count for folder in backend.list_folders(request)}
    assert first["Projects"] == 1
    assert second["Projects"] == 5


def test_list_folders_shows_folders_created_elsewhere(settings, server) -> None:
    backend = _backend(settings, server)
    request = ListFoldersRequest(parent="root", depth=1)
    backend.list_folders(request)

    server.folders["Clients"] = ("IPF.Note", 0)

    assert "Clients" in {folder.name for folder in backend.list_folders(request)}


def test_list_folders_at_depth_zero_refreshes_a_well_known_folder(settings, server) -> None:
    backend = _backend(settings, server)

    server.folders["Inbox"] = ("IPF.Note", 7)

    [inbox] = backend.list_folders(ListFoldersRequest(parent="inbox", depth=0))
    assert inbox.unread_count == 7


def test_resolve_folder_finds_a_folder_created_after_the_tree_was_cached(
    settings, server, monkeypatch
) -> None:
    monkeypatch.setattr(exchange_client_base, "FolderCollection", _IdLookup)
    backend = _backend(settings, server)
    assert backend._resolve_folder("Projects").name == "Projects"

    server.folders["Clients"] = ("IPF.Note", 0)

    assert backend._resolve_folder("Clients").name == "Clients"


def test_resolve_folder_by_name_does_not_ask_exchange_to_resolve_it_as_an_id(
    settings, server, monkeypatch
) -> None:
    _IdLookup.calls = 0
    monkeypatch.setattr(exchange_client_base, "FolderCollection", _IdLookup)
    backend = _backend(settings, server)

    assert backend._resolve_folder("Projects").name == "Projects"
    assert _IdLookup.calls == 0


def test_search_all_folders_includes_folders_created_elsewhere(
    settings, server, monkeypatch
) -> None:
    searched: list[list[str]] = []

    class FakeFolderCollection:
        def __init__(self, account, folders) -> None:
            searched.append([folder.name for folder in folders])

        def filter(self, restriction):
            return self

        def only(self, *fields):
            return self

        def order_by(self, *args):
            return self

        def __getitem__(self, item):
            return []

    monkeypatch.setattr(exchange_client_email, "FolderCollection", FakeFolderCollection)
    backend = _backend(settings, server)
    backend.search_emails(SearchEmailsRequest(query="hello", folder="all"))

    server.folders["Clients"] = ("IPF.Note", 0)
    backend.search_emails(SearchEmailsRequest(query="hello", folder="all"))

    assert "Clients" in searched[-1]


def test_list_calendars_includes_calendars_created_elsewhere(settings, server) -> None:
    backend = _backend(settings, server)
    backend.list_calendars()

    server.folders["Team"] = ("IPF.Appointment", 0)

    assert "Team" in {calendar.name for calendar in backend.list_calendars()}
