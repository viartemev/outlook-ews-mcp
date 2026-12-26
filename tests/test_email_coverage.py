from __future__ import annotations

from datetime import UTC, datetime
from types import SimpleNamespace

import pytest
from exchangelib import HTMLBody, Message, Q
from exchangelib.errors import ErrorAccessDenied, ErrorItemNotFound, UnauthorizedError

from outlook_mcp.errors import APIError, NotFoundError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.models import (
    AddAttachmentRequest,
    BulkDeleteEmailsRequest,
    BulkMarkEmailsRequest,
    BulkMoveEmailsRequest,
    CreateFolderRequest,
    DeleteAttachmentRequest,
    DraftEmailRequest,
    GetEmailsRequest,
    ListCategoriesRequest,
    ListFoldersRequest,
    SearchEmailsRequest,
    SendDraftRequest,
    SendEmailRequest,
)

_FOLDER_ID = "folder-1"


class FakeQuerySet:
    def __init__(self, items, explode: Exception | None = None):
        self.items = list(items)
        self.explode = explode
        self.filters: list = []

    def all(self):
        return self

    def filter(self, *args, **kwargs):
        self.filters.append(kwargs or args)
        return self

    def only(self, *fields):
        self.projected = fields
        return self

    def order_by(self, *fields):
        return self

    def __getitem__(self, item):
        if self.explode is not None:
            raise self.explode
        return self.items[item]


class FakeFolder(FakeQuerySet):
    def __init__(self, items=(), name="Входящие", children=(), explode=None):
        super().__init__(items, explode)
        self.id = _FOLDER_ID
        self.name = name
        self.children = list(children)
        self.parent = None
        self.unread_count = 0
        self.clear_cache = lambda: None
        self.refresh = lambda: None
        self.total_count = len(self.items)


class FakeItem(SimpleNamespace):
    def __init__(self, **kwargs):
        kwargs.setdefault("id", "email-1")
        kwargs.setdefault("subject", "Hello")
        kwargs.setdefault("parent_folder_id", SimpleNamespace(id=_FOLDER_ID))
        kwargs.setdefault("datetime_received", datetime(2026, 4, 7, 10, 0, tzinfo=UTC))
        kwargs.setdefault("is_read", True)
        kwargs.setdefault("categories", [])
        kwargs.setdefault("author", SimpleNamespace(email_address="a@example.com", name="A"))
        kwargs.setdefault("to_recipients", [])
        kwargs.setdefault("attachments", [])
        super().__init__(**kwargs)
        self.saved: list = []
        self.deleted: list = []
        self.trashed = False

    def save(self, **kwargs):
        self.saved.append(kwargs)

    def delete(self, **kwargs):
        self.deleted.append(kwargs)

    def move_to_trash(self):
        self.trashed = True


def _backend(settings, *, folder=None, item=None, **account_extra) -> EWSExchangeBackend:
    from exchangelib.ewsdatetime import EWSTimeZone

    backend = EWSExchangeBackend(settings)
    inbox = folder if folder is not None else FakeFolder()
    fields = {
        "default_timezone": EWSTimeZone("UTC"),
        "inbox": inbox,
        "drafts": FakeFolder(name="Черновики"),
        # Well-known folders _resolve_folder may look up by name.
        "root": SimpleNamespace(
            children=[], tois=SimpleNamespace(children=[inbox]), clear_cache=lambda: None
        ),
        "sent": FakeFolder(name="Отправленные"),
        "trash": FakeFolder(name="Удаленные"),
        "junk": FakeFolder(name="Нежелательная"),
        "calendar": FakeFolder(name="Календарь"),
        "contacts": FakeFolder(name="Контакты"),
    }
    fields.update(account_extra)
    if item is not None:
        fields.setdefault("fetch", lambda **kwargs: iter([item]))
    backend._account = SimpleNamespace(**fields)
    return backend


def test_search_emails_maps_every_filter(settings) -> None:
    folder = FakeFolder([FakeItem()])
    backend = _backend(settings, folder=folder)

    backend.search_emails(
        SearchEmailsRequest(
            from_address="a@example.com",
            subject="report",
            since="2026-04-01",
            before="2026-04-30",
            unread_only=True,
            has_attachments=True,
        )
    )

    from exchangelib.ewsdatetime import EWSTimeZone

    utc = EWSTimeZone("UTC")
    assert folder.filters == [
        (
            Q(
                author__iexact="a@example.com",
                subject__icontains="report",
                is_read=False,
                has_attachments=True,
                datetime_received__gte=datetime(2026, 4, 1, tzinfo=utc),
                datetime_received__lt=datetime(2026, 5, 1, tzinfo=utc),
            ),
        ),
    ]


def test_search_emails_filters_direct_mail_on_the_to_me_flag(settings) -> None:
    folder = FakeFolder([FakeItem(to_me=True)])
    backend = _backend(settings, folder=folder)

    result = backend.search_emails(SearchEmailsRequest(recipient_role="to"))

    assert folder.filters == [(Q(to_me=True),)]
    assert result[0].recipient_role == "to"


def test_search_emails_cc_filter_excludes_mail_that_is_also_to_me(settings) -> None:
    folder = FakeFolder([FakeItem(cc_me=True)])
    backend = _backend(settings, folder=folder)

    result = backend.search_emails(SearchEmailsRequest(recipient_role="cc"))

    [(restriction,)] = folder.filters
    assert restriction.conn_type == Q.AND
    assert Q(cc_me=True) in restriction.children
    [negated] = [child for child in restriction.children if child.conn_type == Q.NOT]
    assert negated.children == [Q(to_me=True)]
    assert result[0].recipient_role == "cc"


@pytest.mark.parametrize(
    ("flags", "role"),
    [
        ({"to_me": True, "cc_me": True}, "to"),
        ({"to_me": False, "cc_me": True}, "cc"),
        ({"to_me": None, "cc_me": None}, None),
        ({}, None),
    ],
)
def test_summary_recipient_role_comes_from_delivery_flags(settings, flags, role) -> None:
    backend = _backend(settings, folder=FakeFolder([FakeItem(**flags)]))

    [summary] = backend.search_emails(SearchEmailsRequest())

    assert summary.recipient_role == role


@pytest.mark.parametrize("preview_chars", [0, 500])
def test_search_emails_projects_bodies_only_for_a_requested_preview(
    settings, preview_chars
) -> None:
    folder = FakeFolder([FakeItem(text_body="fallback", unique_body="new text")])
    backend = _backend(settings, folder=folder)

    [email] = backend.search_emails(
        SearchEmailsRequest(query="report", preview_chars=preview_chars)
    )

    assert ("text_body" in folder.projected) is bool(preview_chars)
    assert ("unique_body" in folder.projected) is bool(preview_chars)
    assert email.preview == ("new text" if preview_chars else "")


def test_search_emails_lists_inbox_with_offset_and_limit(settings) -> None:
    folder = FakeFolder([FakeItem(id=f"email-{i}") for i in range(5)])
    backend = _backend(settings, folder=folder)

    result = backend.search_emails(SearchEmailsRequest(offset=1, limit=2))

    assert [email.id for email in result] == ["email-1", "email-2"]
    assert folder.filters == []


def test_search_emails_caps_total_preview_size(settings) -> None:
    items = [
        FakeItem(unique_body=HTMLBody("<div>A &amp; B</div><p>New text</p>"), text_body="quoted"),
        FakeItem(unique_body=HTMLBody("<div></div>"), text_body="fallback"),
        *[FakeItem(unique_body="я" * 600) for _ in range(26)],
    ]
    backend = _backend(settings, folder=FakeFolder(items))

    result = backend.search_emails(SearchEmailsRequest(preview_chars=500, limit=30))

    assert result[0].preview == "A & B\nNew text"
    assert result[1].preview == "fallback"
    assert len(result[2].preview) == 500
    assert sum(len(email.preview) for email in result) == 12_000
    assert len(result) == len(items)
    assert result[-1].preview == ""


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("query", "hello"),
        ("from_address", "a@example.com"),
        ("subject", "report"),
        ("since", "2026-04-01"),
        ("before", "2026-04-30"),
        ("unread_only", True),
        ("is_read", False),
        ("flag_status", "none"),
        ("category", "Review"),
        ("to_name", "Smith"),
        ("importance", "high"),
        ("has_attachments", False),
        ("recipient_role", "to"),
    ],
)
def test_search_emails_rejects_aqs_combined_with_restrictions(field, value) -> None:
    with pytest.raises(ValueError, match="aqs cannot be combined"):
        SearchEmailsRequest.model_validate({"aqs": "from:ivan", field: value})


@pytest.mark.parametrize("is_read", [True, False])
def test_search_emails_combines_explicit_filters(settings, is_read) -> None:
    folder = FakeFolder()
    backend = _backend(settings, folder=folder)

    backend.search_emails(
        SearchEmailsRequest(
            is_read=is_read,
            flag_status="flagged",
            category="Review",
            to_name="Smith",
            importance="high",
        )
    )

    assert folder.filters == [
        (
            Q(
                is_read=is_read,
                flag_status=2,
                categories="Review",
                display_to__icontains="Smith",
                importance="High",
            ),
        )
    ]


def test_search_emails_negates_both_active_flag_states(settings) -> None:
    folder = FakeFolder()
    backend = _backend(settings, folder=folder)

    backend.search_emails(SearchEmailsRequest(flag_status="none"))

    [(restriction,)] = folder.filters
    assert restriction.conn_type == Q.NOT
    assert restriction.children == [Q(flag_status__in=[1, 2])]


def test_search_emails_rejects_conflicting_read_filters() -> None:
    with pytest.raises(ValueError, match="unread_only=true cannot be combined with is_read=true"):
        SearchEmailsRequest(unread_only=True, is_read=True)


def test_search_emails_maps_a_server_failure(settings) -> None:
    backend = _backend(settings, folder=FakeFolder(explode=UnauthorizedError("bad creds")))

    with pytest.raises(APIError) as excinfo:
        backend.search_emails(SearchEmailsRequest())

    assert excinfo.value.code == "auth_failed"


def test_get_emails_truncates_an_oversized_body(settings) -> None:
    settings.email_body_max_chars = 30_000
    big = "x" * (settings.email_body_max_chars + 100)
    item = Message(id="email-1", text_body=big)
    backend = _backend(settings, item=item)

    [result] = backend.get_emails(GetEmailsRequest(ids=["email-1"])).emails

    assert result.truncated is True
    assert len(result.body_text) == settings.email_body_max_chars


def test_send_email_maps_a_send_failure(settings, monkeypatch) -> None:
    import outlook_mcp.exchange_client.email as email_module

    class ExplodingMessage(FakeItem):
        def __init__(self, **kwargs):
            kwargs.pop("account", None)
            kwargs.pop("folder", None)
            super().__init__(**kwargs)

        def send_and_save(self):
            raise ErrorAccessDenied("relay denied")

    monkeypatch.setattr(email_module, "Message", ExplodingMessage)
    backend = _backend(settings)

    with pytest.raises(APIError) as excinfo:
        backend.send_email(SendEmailRequest(to=["u@example.com"], subject="Hi", body="B"))

    assert excinfo.value.code == "permission_denied"


def test_mark_email_sets_importance(settings) -> None:
    item = FakeItem(importance="Normal")
    backend = _backend(settings, item=item)

    backend.mark_emails(BulkMarkEmailsRequest(ids=["email-1"], importance="high"))

    assert item.importance == "High"
    assert item.saved[-1]["update_fields"] == ["importance"]


def test_mark_email_maps_a_save_failure(settings) -> None:
    item = FakeItem(is_read=False)
    item.save = lambda **kwargs: (_ for _ in ()).throw(ErrorAccessDenied("locked"))
    backend = _backend(settings, item=item)

    result = backend.mark_emails(BulkMarkEmailsRequest(ids=["email-1"], read=True))

    assert result.failed[0].error == "permission_denied"


def _bulk_account(results):
    return {
        "bulk_move": lambda ids, to_folder: results,
        "bulk_copy": lambda ids, to_folder: results,
        "bulk_delete": lambda ids, delete_type: results,
    }


def test_bulk_copy_and_delete_partition_successes_and_failures(settings) -> None:
    results = [("new-1", "ck"), ErrorAccessDenied("locked")]
    backend = _backend(settings, folder=FakeFolder())
    backend._account.bulk_copy = lambda ids, to_folder: results
    backend._account.bulk_delete = lambda ids, delete_type: [None, ErrorAccessDenied("x")]

    copied = backend.copy_emails(BulkMoveEmailsRequest(ids=["a", "b"], folder="inbox"))
    assert [r.id for r in copied.succeeded] == ["a"]
    assert [f.id for f in copied.failed] == ["b"]

    deleted = backend.delete_emails(BulkDeleteEmailsRequest(ids=["a", "b"]))
    assert [r.id for r in deleted.succeeded] == ["a"]
    assert [f.id for f in deleted.failed] == ["b"]


def test_bulk_delete_treats_not_found_as_idempotent_success(settings) -> None:
    backend = _backend(settings)
    backend._account.bulk_delete = lambda ids, delete_type: [ErrorItemNotFound("gone")]

    result = backend.delete_emails(BulkDeleteEmailsRequest(ids=["meeting-response-id"]))

    assert [r.id for r in result.succeeded] == ["meeting-response-id"]
    assert result.failed == []


def test_bulk_operations_map_a_wholesale_failure(settings) -> None:
    backend = _backend(settings, folder=FakeFolder())
    backend._account.bulk_move = lambda ids, to_folder: (_ for _ in ()).throw(
        UnauthorizedError("bad creds")
    )

    with pytest.raises(APIError) as excinfo:
        backend.move_emails(BulkMoveEmailsRequest(ids=["a"], folder="inbox"))

    assert excinfo.value.code == "auth_failed"


def test_thread_subject_fallback_maps_a_search_failure(settings) -> None:
    backend = _backend(settings)
    folder = FakeFolder(explode=UnauthorizedError("bad creds"))

    with pytest.raises(APIError) as excinfo:
        backend._thread_items(folder, None, "Re: Hello", 20)

    assert excinfo.value.code == "auth_failed"


def test_list_folders_reports_children_to_the_requested_depth(settings) -> None:
    leaf = FakeFolder(name="Leaf")
    child = FakeFolder(name="Child", children=[leaf])
    backend = _backend(settings, folder=FakeFolder(name="Входящие", children=[child]))

    result = backend.list_folders(ListFoldersRequest(parent="inbox", depth=2))

    assert result[0].name == "Child"
    assert result[0].children[0].name == "Leaf"


def test_list_folders_name_search_reaches_nested_matches_from_mailbox_root(settings) -> None:
    nested = FakeFolder(name="Projects")
    nested.id = "nested"
    projects = FakeFolder(name="Projects", children=[nested])
    projects.id = "outer"
    inbox = FakeFolder(name="Inbox", children=[projects])
    store = FakeFolder(name="Top of Information Store", children=[inbox])
    root = FakeFolder(name="root", children=[store])
    nested.parent, projects.parent, inbox.parent, store.parent = projects, inbox, store, root
    backend = _backend(settings, folder=inbox, root=root)

    matches = backend.list_folders(ListFoldersRequest(name="Projects"))
    path = "root/Top of Information Store/Inbox/Projects"
    assert [(f.id, f.path, f.children) for f in matches] == [
        ("outer", path, []),
        ("nested", f"{path}/Projects", []),
    ]
    assert backend.list_folders(ListFoldersRequest(name="Projects", depth=2)) == []
    assert backend.list_folders(ListFoldersRequest(name="Projects", depth=3)) == matches[:1]
    [top] = backend.list_folders(ListFoldersRequest())
    assert [(f.name, f.children) for f in top.children] == [("Inbox", [])]


def test_list_folders_by_name_returns_all_exact_matches_with_paths(settings) -> None:
    nested = FakeFolder(name="Projects", children=[FakeFolder(name="Private")])
    nested.id = "nested"
    parent = FakeFolder(name="Work", children=[nested])
    nested.parent = parent
    direct = FakeFolder(name="PROJECTS")
    direct.id = "direct"
    inbox = FakeFolder(name="Inbox", children=[direct, parent, FakeFolder(name="Projects 2")])
    direct.parent = parent.parent = inbox
    backend = _backend(settings, folder=inbox)

    folders = backend.list_folders(ListFoldersRequest(parent="inbox", name="projects", depth=3))

    assert [(f.id, f.path, f.children) for f in folders] == [
        ("direct", "Inbox/PROJECTS", []),
        ("nested", "Inbox/Work/Projects", []),
    ]


def test_list_folders_by_name_respects_depth_and_parent(settings) -> None:
    target = FakeFolder(name="Планы")
    child = FakeFolder(name="Work", children=[target])
    inbox = FakeFolder(name="Inbox", children=[child])
    backend = _backend(settings, folder=inbox, root=FakeFolder(children=[target]))

    def names(name, depth):
        request = ListFoldersRequest(parent="inbox", name=name, depth=depth)
        return [f.name for f in backend.list_folders(request)]

    assert names("планы", 1) == []
    assert names("планы", 2) == ["Планы"]
    assert names("Inbox", 0) == ["Inbox"]
    assert names("Work", 0) == []
    assert names("Inbox", 1) == []


def test_create_folder_maps_a_save_failure(settings, monkeypatch) -> None:
    import outlook_mcp.exchange_client.email as email_module

    class ExplodingFolder(FakeItem):
        def __init__(self, **kwargs):
            kwargs.pop("parent", None)
            super().__init__(**kwargs)

        def save(self, **kwargs):
            raise ErrorAccessDenied("no rights here")

    monkeypatch.setattr(email_module, "Folder", ExplodingFolder)
    parent = FakeFolder()
    parent.root = SimpleNamespace(id="root")
    backend = _backend(settings, folder=parent)

    with pytest.raises(APIError) as excinfo:
        backend.create_folder(CreateFolderRequest(name="X", parent="inbox"))

    assert excinfo.value.code == "permission_denied"


def test_create_draft_and_send_draft(settings, monkeypatch) -> None:
    import outlook_mcp.exchange_client.email as email_module

    class DraftMessage(FakeItem):
        def __init__(self, **kwargs):
            kwargs.pop("account", None)
            kwargs.pop("folder", None)
            kwargs.setdefault("id", "draft-1")
            kwargs.setdefault("is_draft", True)
            super().__init__(**kwargs)

        def send(self, **kwargs):
            self.sent = True

    monkeypatch.setattr(email_module, "Message", DraftMessage)
    backend = _backend(settings)

    created = backend.create_draft(DraftEmailRequest(to=["u@example.com"], subject="S", body="B"))
    assert created.status == "draft"

    draft = DraftMessage()
    backend._account.primary_smtp_address = "u@example.com"
    backend._account.fetch = lambda **kwargs: iter([draft])
    sent = backend.send_draft(SendDraftRequest(id="draft-1", confirmation_timeout_seconds=0))
    # The draft's id dies the moment it is sent; it must not be echoed back.
    assert sent.id is None
    assert sent.status == "submitted"
    assert draft.sent is True


def test_add_attachment_requires_a_root_for_relative_paths(settings) -> None:
    backend = _backend(settings)
    assert settings.attachment_root is None

    with pytest.raises(APIError) as excinfo:
        backend.add_attachment(AddAttachmentRequest(email_id="email-1", path="note.txt"))

    assert excinfo.value.code == "validation_error"


def test_add_attachment_names_a_missing_file(settings, tmp_path) -> None:
    backend = _backend(settings.model_copy(update={"attachment_root": tmp_path}))

    with pytest.raises(APIError) as excinfo:
        backend.add_attachment(
            AddAttachmentRequest(email_id="email-1", path=tmp_path / "absent.txt")
        )

    assert excinfo.value.code == "validation_error"
    assert "absent.txt" in str(excinfo.value.details)


def test_add_attachment_maps_an_attach_failure(settings, tmp_path) -> None:
    source = tmp_path / "note.txt"
    source.write_text("hi")
    item = FakeItem()
    item.attach = lambda a: (_ for _ in ()).throw(ErrorAccessDenied("read only"))
    backend = _backend(settings.model_copy(update={"attachment_root": tmp_path}), item=item)

    with pytest.raises(APIError) as excinfo:
        backend.add_attachment(AddAttachmentRequest(email_id="email-1", path=source))

    assert excinfo.value.code == "permission_denied"


def test_delete_attachment_maps_a_detach_failure(settings) -> None:
    attachment = SimpleNamespace(attachment_id=SimpleNamespace(id="att-1"), name="x")
    item = FakeItem(attachments=[attachment])
    item.detach = lambda a: (_ for _ in ()).throw(ErrorAccessDenied("locked"))
    backend = _backend(settings, item=item)

    with pytest.raises(APIError) as excinfo:
        backend.delete_attachment(
            DeleteAttachmentRequest(email_id="email-1", attachment_id="att-1")
        )

    assert excinfo.value.code == "permission_denied"


def test_delete_attachment_reports_an_unknown_id_as_not_found(settings) -> None:
    item = FakeItem(attachments=[])
    backend = _backend(settings, item=item)

    with pytest.raises(NotFoundError):
        backend.delete_attachment(DeleteAttachmentRequest(email_id="email-1", attachment_id="nope"))


def test_list_categories_fallback_skips_blank_names_and_maps_failures(settings) -> None:
    backend = _backend(settings)
    backend._master_category_list = lambda: None
    good = FakeFolder([FakeItem(categories=["  ", "Ops"])])
    backend._resolve_folder = lambda value: good

    result = backend.list_categories(ListCategoriesRequest(folders=["inbox"]))
    assert [(u.name, u.count) for u in result] == [("Ops", 1)]

    backend._resolve_folder = lambda value: FakeFolder(explode=UnauthorizedError("bad creds"))
    with pytest.raises(APIError):
        backend.list_categories(ListCategoriesRequest(folders=["inbox"]))


def test_master_category_list_handles_missing_and_bad_color_values(settings) -> None:
    xml = (
        b'<categories xmlns="CategoryList.xsd">'
        b'<category name="A" color="oops" usageCount="1"/>'
        b"</categories>"
    )
    backend = _backend(
        settings,
        calendar=SimpleNamespace(get_user_configuration=lambda name: SimpleNamespace(xml_data=xml)),
    )

    result = backend._master_category_list()

    assert result[0].color is None

    backend._account.calendar = SimpleNamespace(
        get_user_configuration=lambda name: SimpleNamespace(xml_data=None)
    )
    assert backend._master_category_list() is None
