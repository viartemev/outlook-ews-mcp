"""Local file access for attachments: the backend is the only gate.

Every tool that reads a local file into a message (send_email, reply_email,
forward_email, create_draft, create_reply_draft, update_draft, add_attachment) and
get_attachment's save_path go through these checks. All of them run before
Exchange is touched, so a rejected request has no side effects.
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from outlook_mcp.errors import APIError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.exchange_client.email import _SOURCE_FILE_FLAGS, _open_beneath
from outlook_mcp.models import (
    AddAttachmentRequest,
    CreateReplyDraftRequest,
    ForwardEmailRequest,
    GetAttachmentRequest,
    ReplyEmailRequest,
    SendEmailRequest,
)


class _Untouchable:
    """Stands in for the Exchange account: any use of it fails the test."""

    def __getattr__(self, name: str):
        raise AssertionError(f"Exchange was touched ({name}) before validation finished")


def _backend(settings, root: Path | None) -> EWSExchangeBackend:
    backend = EWSExchangeBackend(settings.model_copy(update={"attachment_root": root}))
    backend._account = _Untouchable()  # type: ignore[assignment]
    return backend


def _rejected(call) -> APIError:
    with pytest.raises(APIError) as excinfo:
        call()
    assert excinfo.value.code == "validation_error"
    return excinfo.value


def _reasons(error: APIError) -> str:
    return " | ".join(detail["reason"] for detail in error.details)


def test_no_attachments_need_no_root(settings) -> None:
    assert _backend(settings, None)._read_attachments([]) == []


def test_local_files_are_refused_without_a_root(settings, tmp_path: Path) -> None:
    existing = tmp_path / "ok.txt"
    existing.write_text("hello")

    error = _rejected(lambda: _backend(settings, None)._read_attachments([existing]))

    assert "EXCHANGE_ATTACHMENT_ROOT is not set" in _reasons(error)


def test_a_file_inside_the_root_is_read(settings, tmp_path: Path) -> None:
    (tmp_path / "ok.txt").write_bytes(b"hello")

    [attachment] = _backend(settings, tmp_path)._read_attachments([tmp_path / "ok.txt"])

    assert (attachment.name, attachment.content) == ("ok.txt", b"hello")


def test_a_relative_path_resolves_against_the_root_not_the_cwd(
    settings, tmp_path: Path, monkeypatch
) -> None:
    root = tmp_path / "root"
    root.mkdir()
    (root / "note.txt").write_bytes(b"from root")
    cwd = tmp_path / "cwd"
    cwd.mkdir()
    (cwd / "note.txt").write_bytes(b"from cwd")
    monkeypatch.chdir(cwd)

    [attachment] = _backend(settings, root)._read_attachments([Path("note.txt")])

    assert attachment.content == b"from root"


@pytest.mark.parametrize("path", ["../secret.txt", "{outside}"])
def test_paths_outside_the_root_are_refused(settings, tmp_path: Path, path: str) -> None:
    root = tmp_path / "root"
    root.mkdir()
    outside = tmp_path / "secret.txt"
    outside.write_text("secret")

    error = _rejected(
        lambda: _backend(settings, root)._read_attachments([Path(path.format(outside=outside))])
    )

    assert "path outside EXCHANGE_ATTACHMENT_ROOT" in _reasons(error)


def test_a_symlink_inside_the_root_cannot_point_outside_it(settings, tmp_path: Path) -> None:
    root = tmp_path / "root"
    root.mkdir()
    (tmp_path / "secret.txt").write_text("secret")
    (root / "link.txt").symlink_to(tmp_path / "secret.txt")

    error = _rejected(lambda: _backend(settings, root)._read_attachments([root / "link.txt"]))

    assert "path outside EXCHANGE_ATTACHMENT_ROOT" in _reasons(error)


def test_a_symlink_swapped_in_after_the_path_check_is_not_followed(tmp_path: Path) -> None:
    """The open walks from the root with O_NOFOLLOW, so a directory or file replaced
    by a symlink between the confinement check and the open cannot redirect the read."""
    (tmp_path / "real").mkdir()
    (tmp_path / "real" / "note.txt").write_text("hi")
    (tmp_path / "swapped").symlink_to(tmp_path / "real")
    (tmp_path / "real" / "link.txt").symlink_to(tmp_path / "real" / "note.txt")

    with pytest.raises(OSError):
        _open_beneath(tmp_path, Path("swapped/note.txt"), _SOURCE_FILE_FLAGS)
    with pytest.raises(OSError):
        _open_beneath(tmp_path, Path("real/link.txt"), _SOURCE_FILE_FLAGS)


def test_missing_files_are_named(settings, tmp_path: Path) -> None:
    error = _rejected(
        lambda: _backend(settings, tmp_path)._read_attachments([tmp_path / "no-such-file.txt"])
    )

    assert f"missing file: {tmp_path / 'no-such-file.txt'}" in _reasons(error)


@pytest.mark.skipif(
    not hasattr(os, "geteuid") or os.geteuid() == 0, reason="root ignores file permissions"
)
def test_an_unreadable_file_is_a_validation_error(settings, tmp_path: Path) -> None:
    locked = tmp_path / "locked.txt"
    locked.write_text("secret")
    locked.chmod(0)

    try:
        error = _rejected(lambda: _backend(settings, tmp_path)._read_attachments([locked]))
    finally:
        locked.chmod(0o600)

    assert f"cannot open {locked}" in _reasons(error)


def test_directories_are_not_regular_files(settings, tmp_path: Path) -> None:
    (tmp_path / "dir").mkdir()

    error = _rejected(lambda: _backend(settings, tmp_path)._read_attachments([tmp_path / "dir"]))

    assert "not a regular file" in _reasons(error)


def test_the_count_limit_is_checked_before_any_file_is_opened(settings, tmp_path: Path) -> None:
    settings.attachment_max_count = 2
    # None of these exist: a count error proves no file was looked at first.
    paths = [tmp_path / f"f{i}.txt" for i in range(3)]

    error = _rejected(lambda: _backend(settings, tmp_path)._read_attachments(paths))

    assert "EXCHANGE_ATTACHMENT_MAX_COUNT=2" in _reasons(error)


def test_an_oversized_file_is_reported_with_its_size(settings, tmp_path: Path) -> None:
    settings.attachment_max_size_mb = 1
    oversized = tmp_path / "big.bin"
    oversized.write_bytes(b"x" * (1024 * 1024 + 1))

    error = _rejected(lambda: _backend(settings, tmp_path)._read_attachments([oversized]))

    assert "EXCHANGE_ATTACHMENT_MAX_SIZE_MB=1" in _reasons(error)
    assert f"({1024 * 1024 + 1} bytes)" in _reasons(error)


def test_the_combined_size_is_limited(settings, tmp_path: Path) -> None:
    settings.attachment_max_total_size_mb = 1
    paths = []
    for i in range(2):
        path = tmp_path / f"f{i}.bin"
        path.write_bytes(b"x" * (600 * 1024))
        paths.append(path)

    error = _rejected(lambda: _backend(settings, tmp_path)._read_attachments(paths))

    assert "EXCHANGE_ATTACHMENT_MAX_TOTAL_SIZE_MB=1" in _reasons(error)


@pytest.mark.parametrize(
    ("method", "request_"),
    [
        (
            "send_email",
            SendEmailRequest(to=["u@example.com"], subject="S", body="B", attachments=["x.txt"]),
        ),
        ("reply_email", ReplyEmailRequest(id="msg-1", body="B", attachments=["x.txt"])),
        (
            "create_reply_draft",
            CreateReplyDraftRequest(id="msg-1", body="B", attachments=["x.txt"]),
        ),
        (
            "forward_email",
            ForwardEmailRequest(id="msg-1", to=["u@example.com"], attachments=["x.txt"]),
        ),
        ("add_attachment", AddAttachmentRequest(email_id="msg-1", path="x.txt")),
    ],
)
def test_entry_points_validate_before_touching_exchange(
    settings, tmp_path: Path, method: str, request_
) -> None:
    backend = _backend(settings, tmp_path)

    error = _rejected(lambda: getattr(backend, method)(request_))

    assert f"missing file: {tmp_path / 'x.txt'}" in _reasons(error)


def test_add_attachment_reports_its_own_field(settings) -> None:
    error = _rejected(
        lambda: _backend(settings, None).add_attachment(
            AddAttachmentRequest(email_id="msg-1", path="note.txt")
        )
    )

    assert error.details[0]["field"] == "path"


class TestSavePath:
    def _get(self, backend: EWSExchangeBackend, save_path) -> APIError:
        request = GetAttachmentRequest(email_id="msg-1", attachment_id="att-1", save_path=save_path)
        return _rejected(lambda: backend.get_attachment(request))

    def test_refused_without_a_root(self, settings, tmp_path: Path) -> None:
        error = self._get(_backend(settings, None), tmp_path / "downloads")

        assert "EXCHANGE_ATTACHMENT_ROOT is not set" in _reasons(error)
        assert error.details[0]["field"] == "save_path"

    def test_refused_outside_the_root(self, settings, tmp_path: Path) -> None:
        root = tmp_path / "root"
        root.mkdir()

        error = self._get(_backend(settings, root), tmp_path / "elsewhere")

        assert "path outside EXCHANGE_ATTACHMENT_ROOT" in _reasons(error)
        assert not (tmp_path / "elsewhere").exists()

    def test_relative_resolves_against_the_root(
        self, settings, tmp_path: Path, monkeypatch
    ) -> None:
        root = tmp_path / "root"
        root.mkdir()
        monkeypatch.chdir(tmp_path)

        fd, directory = _backend(settings, root)._open_download_directory(Path("downloads"))
        os.close(fd)

        assert directory == root.resolve() / "downloads"
        assert (root / "downloads").is_dir()
        assert not (tmp_path / "downloads").exists()

    def test_a_file_in_the_way_is_reported(self, settings, tmp_path: Path) -> None:
        (tmp_path / "taken").write_text("not a directory")

        error = self._get(_backend(settings, tmp_path), tmp_path / "taken")

        assert f"cannot use {tmp_path / 'taken'}" in _reasons(error)
