"""The file a tool reads is the file its check named.

``resolve_attachment_path`` checks a path, and ``open_attachment`` opens the file it
named: from the attachments folder down, one folder at a time, never through a link
and never upwards, a regular file only. Size and content then come from that open
file, and a tool opens every file before its first write to Graph.

These tests hold every tool that reads a host file to the file its check named, in
both ways of opening: one folder at a time, and the comparison after opening that
stands in where a platform has no folder-relative open (Windows), with and without
a path for the open file to compare. Then what has to keep working: links that stay
inside the folder, a folder reached through a link, a narrowed folder, ``~``,
relative names, and names with spaces and non-ASCII characters.
"""

from __future__ import annotations

import asyncio
import ctypes
import errno
import os
import struct
import sys
import threading
import time
import types
import zlib
from pathlib import Path
from unittest.mock import AsyncMock, MagicMock

import httpx
import pytest

from outlook_mcp.config import Config
from outlook_mcp.tools import (
    calendar_attachments,
    contact_photos,
    mail_attachments,
    todo_attachments,
)
from outlook_mcp.tools.mail_attachments import resolve_attachment_path

ID = "AAMkAGI2TG93AAA="
UPLOAD_URL = "https://outlook.office.com/api/upload/session"
# The file every tool is asked for, one folder down, so a folder can change too.
NAME = "sub/card.png"

# Small numbers in place of 3 MiB and 3.2 MB, so a "large" file is a few KB.
THRESHOLD = 1000
CHUNK = 400


def png(text: bytes) -> bytes:
    """A complete 1x1 PNG carrying ``text``: the photo tool reads the type from the bytes."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        return (
            struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
        )

    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
        + chunk(b"tEXt", b"c\x00" + text)
        + chunk(b"IDAT", zlib.compress(b"\x00\x00\x00\x00"))
        + chunk(b"IEND", b"")
    )


SMALL, LARGE = png(b"inside"), png(b"inside" * 300)
# What sits outside the folder, the same size class as the file it stands in for.
ELSEWHERE = {SMALL: png(b"elsewhere"), LARGE: png(b"elsewhere" * 300)}
PIPED = png(b"from a pipe")
assert len(SMALL) < THRESHOLD < len(LARGE)


# ── the folders, and Graph ─────────────────────────────────────────────


STEPWISE = "one folder at a time"
AFTER_OPENING = "checked after opening"
NO_PATH = "checked after opening, no path for the open file"


def _path_of_open_file_here(fd: int) -> str | None:
    """This platform's own path for an open file, standing in for the call to Windows."""
    if sys.platform == "darwin":
        import fcntl

        return os.fsdecode(fcntl.fcntl(fd, fcntl.F_GETPATH, bytes(1024)).split(b"\0", 1)[0])
    if os.path.isdir("/proc/self/fd"):
        return os.readlink(f"/proc/self/fd/{fd}")
    return None


@pytest.fixture(params=[STEPWISE, AFTER_OPENING, NO_PATH])
def way(request, monkeypatch):
    """The ways ``open_attachment`` opens a file. The last two are what Windows has.

    On Windows they run as they are, the second asking Windows itself. Elsewhere the
    second gets this platform's path for the open file. The third is a drive that
    gives no such path.
    """
    if request.param == STEPWISE:
        if os.open not in os.supports_dir_fd:
            pytest.skip("this platform has no folder-relative open")
        return request.param
    monkeypatch.setattr(mail_attachments, "_OPENS_STEPWISE", False)
    if request.param == NO_PATH:
        monkeypatch.setattr(mail_attachments, "_path_of_open_file", lambda fd: None)
    elif os.name != "nt":
        monkeypatch.setattr(mail_attachments, "_path_of_open_file", _path_of_open_file_here)
    return request.param


# Windows keeps the name of a file where it is while Python has the file open, so a
# test that changes the name of an open file has nothing to run on there.
open_file_names_can_change = pytest.mark.skipif(
    os.name == "nt", reason="Windows does not let the name of an open file change"
)


@pytest.fixture
def limits(monkeypatch):
    monkeypatch.setattr(mail_attachments, "_LARGE_FILE_THRESHOLD", THRESHOLD)
    monkeypatch.setattr(mail_attachments, "_UPLOAD_CHUNK_SIZE", CHUNK)


class Folders:
    """An attachments folder and a folder outside it, each with ``sub/card.png``."""

    def __init__(self, tmp_path: Path):
        self.inside = tmp_path / "attachments"
        self.outside = tmp_path / "outside"
        for root in (self.inside, self.outside):
            (root / "sub").mkdir(parents=True)
        self.file = self.inside / NAME
        self.config = Config(client_id="test", attachments_dir=str(self.inside))
        self._held: list[int] = []
        self._timers: list[threading.Timer] = []

    def stage(self, content: bytes) -> None:
        self.file.write_bytes(content)
        (self.outside / NAME).write_bytes(ELSEWHERE[content])

    # What the path can become after it was checked.

    def file_becomes_a_link(self) -> None:
        self.file.unlink()
        _symlink(self.outside / NAME, self.file)

    def folder_becomes_a_link(self) -> None:
        (self.inside / "sub").rename(self.inside / "sub.was")
        _symlink(self.outside / "sub", self.inside / "sub")

    def file_becomes_a_pipe(self) -> None:
        """A pipe with bytes waiting. Its writer closes after two seconds, so a reader
        that waits for the end of the pipe gets there and the test fails in good time."""
        self.file.unlink()
        os.mkfifo(self.file)
        writer = os.open(self.file, os.O_RDWR | os.O_NONBLOCK)
        os.write(writer, PIPED)
        self._held.append(writer)
        self._later(self._close_held)

    def pipe_nobody_writes_to(self, path: Path) -> None:
        """A pipe whose other end is not open. One opens after two seconds, so an open
        that waits for it returns and the test fails in good time."""
        os.mkfifo(path)
        self._later(lambda: self._held.append(os.open(path, os.O_RDWR | os.O_NONBLOCK)))

    def _later(self, action) -> None:
        timer = threading.Timer(2.0, action)
        self._timers.append(timer)
        timer.start()

    def _close_held(self) -> None:
        while self._held:
            os.close(self._held.pop())

    def settle(self) -> None:
        """Stop the timers and close what a pipe held open, so open files can be counted."""
        for timer in self._timers:
            timer.cancel()
            timer.join()
        self._close_held()


CHANGES = ["file_becomes_a_link", "folder_becomes_a_link", "file_becomes_a_pipe"]


def _symlink(target: Path, link: Path) -> None:
    try:
        link.symlink_to(target, target_is_directory=target.is_dir())
    except (OSError, NotImplementedError):
        pytest.skip("this platform or account cannot create symlinks")


@pytest.fixture
def folders(tmp_path):
    made = Folders(tmp_path)
    yield made
    made.settle()


def _made() -> MagicMock:
    """What Graph answers a create with: an id and a name."""
    made = MagicMock(id=ID)
    made.name = "card.png"
    return made


class Graph:
    """A Graph client for all five tools that records every write and every file body."""

    def __init__(self, monkeypatch):
        self.writes: list[str] = []
        self.bodies: list[bytes] = []
        self.announced: list[int] = []
        self.when: dict[str, object] = {}

        client = self.client = MagicMock()
        message = client.me.messages.by_message_id.return_value
        message.get = AsyncMock(side_effect=self._answer("isDraft", MagicMock(is_draft=True)))
        client.me.messages.post = AsyncMock(side_effect=self._write("draft", _made()))
        client.me.send_mail.post = AsyncMock(side_effect=self._write("sendMail", None))
        message.send.post = AsyncMock(side_effect=self._write("send", None))
        event = client.me.events.by_event_id.return_value
        task = client.me.todo.lists.by_todo_task_list_id.return_value.tasks.by_todo_task_id
        for item in (message, event, task.return_value):
            item.attachments.post = AsyncMock(side_effect=self._write("attachment", _made()))
            item.attachments.create_upload_session.post = AsyncMock(
                side_effect=self._write("uploadSession", MagicMock(upload_url=UPLOAD_URL))
            )
        client.me.contacts.by_contact_id.return_value.photo.content.put = AsyncMock(
            side_effect=self._write("photo", None)
        )

        def chunk(request: httpx.Request) -> httpx.Response:
            self._seen("chunk", request.content)
            span, total = request.headers["Content-Range"].removeprefix("bytes ").split("/")
            return httpx.Response(201 if int(span.split("-")[1]) + 1 == int(total) else 202)

        self._client, self._monkeypatch = httpx.AsyncClient, monkeypatch
        self.uploads_are_answered_by(chunk)

    def uploads_are_answered_by(self, handler) -> None:
        """Send every chunk of an upload session to ``handler``."""
        real, transport = self._client, httpx.MockTransport(handler)
        self._monkeypatch.setattr(httpx, "AsyncClient", lambda *a, **k: real(transport=transport))

    def _seen(self, name: str, *sent: object) -> None:
        self.writes.append(name)
        for item in sent:
            if isinstance(item, bytes):
                self.bodies.append(item)
                continue
            upload = getattr(item, "attachment_item", None)
            if upload is not None:
                self.announced.append(upload.size)
            holder = getattr(item, "message", None) or item
            for attachment in [item, *(getattr(holder, "attachments", None) or [])]:
                content = getattr(attachment, "content_bytes", None)
                if isinstance(content, bytes):
                    self.bodies.append(content)
        self._run(name)

    def _run(self, name: str) -> None:
        then = self.when.pop(name, None)
        if then:
            then()

    def _write(self, name: str, answer: object):
        async def write(*sent, **_):
            self._seen(name, *sent)
            return answer

        return write

    def _answer(self, name: str, answer: object):
        async def read(*_, **__):
            self._run(name)
            return answer

        return read


@pytest.fixture
def graph(monkeypatch):
    return Graph(monkeypatch)


async def to_draft(graph, config, paths):
    return await mail_attachments.attach_to_draft(graph.client, ID, paths, config=config)


async def send(graph, config, paths):
    return await mail_attachments.send_with_attachments(
        graph.client, ["someone@example.com"], "subject", "body", paths, config=config
    )


async def to_event(graph, config, paths):
    return await calendar_attachments.attach_to_event(graph.client, ID, paths, config=config)


async def to_task(graph, config, paths):
    (path,) = paths
    return await todo_attachments.upload_task_attachment(graph.client, ID, path, ID, config=config)


async def as_photo(graph, config, paths):
    (path,) = paths
    return await contact_photos.set_contact_photo(graph.client, ID, path, config=config)


# Every read of a host file a tool argument names, small and through an upload session.
READS = [
    pytest.param(to_draft, SMALL, id="draft"),
    pytest.param(to_draft, LARGE, id="draft-upload-session"),
    pytest.param(send, SMALL, id="send"),
    pytest.param(send, LARGE, id="send-upload-session"),
    pytest.param(to_event, SMALL, id="event"),
    pytest.param(to_event, LARGE, id="event-upload-session"),
    pytest.param(to_task, SMALL, id="task"),
    pytest.param(as_photo, SMALL, id="contact-photo"),
]
UPLOADS = [
    pytest.param(to_draft, id="draft"),
    pytest.param(send, id="send"),
    pytest.param(to_event, id="event"),
]


@pytest.fixture
def after_the_check(monkeypatch):
    """Run a change once, after the tool's check."""
    done: list[Path] = []

    def arm(path: Path, change) -> list[Path]:
        real, checked = os.path.isfile, path.resolve()

        def isfile(candidate):
            found = real(candidate)
            if found and not done and Path(candidate) == checked:
                done.append(checked)
                change()
            return found

        monkeypatch.setattr(os.path, "isfile", isfile)
        return done

    return arm


@pytest.fixture
def after_the_open(monkeypatch):
    """Run a change once, when a tool has opened ``path``."""
    done: list[str] = []

    def arm(path: Path, change) -> list[str]:
        real, checked = mail_attachments.open_attachment, str(path.resolve())

        def opening(candidate, config):
            file = real(candidate, config)
            if not done and candidate == checked:
                done.append(candidate)
                change()
            return file

        monkeypatch.setattr(mail_attachments, "open_attachment", opening)
        return done

    return arm


def _open_files() -> int | None:
    """How many files this process has open, where the platform can say."""
    return len(os.listdir("/dev/fd")) if os.path.isdir("/dev/fd") else None


# ── a path that changes after it was checked ───────────────────────────


@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize("change", CHANGES)
@pytest.mark.parametrize(("tool", "content"), READS)
async def test_a_path_that_changed_after_the_check_is_refused_and_nothing_is_sent(
    folders, graph, after_the_check, tool, content, change
):
    if change == "file_becomes_a_pipe" and not hasattr(os, "mkfifo"):
        pytest.skip("this platform has no named pipes in a folder")
    folders.stage(content)
    changed = after_the_check(folders.file, getattr(folders, change))
    before = _open_files()
    started = time.monotonic()

    with pytest.raises(ValueError, match=r"^Could not open card\.png in attachments_dir: ") as info:
        await tool(graph, folders.config, [NAME])

    assert changed, "the path never changed, so nothing was tested"
    assert time.monotonic() - started < 1.5, "the open waited on the pipe"
    assert graph.writes == []
    # Plain: the file's name and why, no folder and nothing of any file.
    assert str(folders.outside) not in str(info.value)
    assert str(folders.inside) not in str(info.value)
    folders.settle()
    assert _open_files() == before


@open_file_names_can_change
@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize("content", [SMALL, LARGE], ids=["inline", "upload-session"])
async def test_a_draft_reads_only_the_file_its_check_named(folders, graph, content):
    """The draft is read before the file is sent, and the file was opened before that."""
    folders.stage(content)
    graph.when["isDraft"] = folders.file_becomes_a_link

    await to_draft(graph, folders.config, [NAME])

    assert b"".join(graph.bodies) == content


@pytest.mark.usefixtures("way")
async def test_an_event_reads_only_the_file_its_check_named(folders, graph):
    folders.stage(SMALL)
    (folders.inside / "first.txt").write_bytes(b"first")
    graph.when["attachment"] = folders.file_becomes_a_link

    await to_event(graph, folders.config, ["first.txt", NAME])

    assert graph.bodies == [b"first", SMALL]


@open_file_names_can_change
@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize("tool", UPLOADS)
async def test_an_upload_session_sends_the_file_that_was_opened_whatever_the_path_becomes(
    folders, graph, tool
):
    """The file is open before Graph is asked for the session, and every chunk is read
    from that one open file."""
    folders.stage(LARGE)
    graph.when["uploadSession"] = folders.file_becomes_a_link

    await tool(graph, folders.config, [NAME])

    assert graph.announced == [len(LARGE)]
    assert b"".join(graph.bodies) == LARGE
    assert graph.writes.count("chunk") > 1


@open_file_names_can_change
@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize(
    ("opened", "then_at_its_name"),
    [(LARGE, LARGE + b"\x00" * 700), (LARGE, SMALL), (SMALL, LARGE)],
    ids=["large-then-longer", "large-then-small", "small-then-large"],
)
@pytest.mark.parametrize("tool", UPLOADS)
async def test_size_and_size_class_are_the_open_files_not_its_names(
    folders, graph, after_the_open, tool, opened, then_at_its_name
):
    """Another file takes the name once the tool has the file open. What is sent, how
    (inline or an upload session) and the size Graph is told all stay the open file's."""
    folders.stage(opened)
    other = folders.inside / "other"
    other.write_bytes(then_at_its_name)
    changed = after_the_open(folders.file, lambda: other.replace(folders.file))

    await tool(graph, folders.config, [NAME])

    assert changed, "the name never changed, so nothing was tested"
    assert b"".join(graph.bodies) == opened
    assert graph.announced == ([len(opened)] if opened is LARGE else [])


@pytest.mark.usefixtures("limits")
def test_an_inline_read_stops_one_byte_past_the_limit(folders):
    """A file longer than its size said is refused, not read whole."""
    folders.file.write_bytes(LARGE)

    with open(folders.file, "rb") as f:
        with pytest.raises(ValueError, match=r"card\.png grew past the inline limit"):
            mail_attachments._inline_attachment(str(folders.file), f)
        assert f.tell() == THRESHOLD + 1


@pytest.mark.usefixtures("limits")
async def test_an_upload_sends_no_more_than_the_size_graph_was_told(folders, graph):
    folders.file.write_bytes(LARGE + b"appended since")

    with open(folders.file, "rb") as f:
        await mail_attachments._upload_large_file(UPLOAD_URL, f, len(LARGE))

    assert b"".join(graph.bodies) == LARGE


# ── every file is open before the first write to Graph ─────────────────


@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize("why", ["became a link", "may not be read"])
@pytest.mark.parametrize("content", [SMALL, LARGE], ids=["inline", "upload-session"])
@pytest.mark.parametrize("tool", UPLOADS)
async def test_a_file_that_cannot_be_opened_attaches_nothing(
    folders, graph, after_the_check, tool, content, why
):
    """Not the files before it either, and no draft is left behind. The files opened
    before it are closed."""
    folders.stage(content)
    (folders.inside / "first.txt").write_bytes(b"first")
    (folders.inside / "first.bin").write_bytes(LARGE)
    if why == "became a link":
        after_the_check(folders.file, folders.file_becomes_a_link)
    elif os.name == "nt" or os.geteuid() == 0:
        pytest.skip("file permissions do not keep this account from reading")
    else:
        folders.file.chmod(0)
    before = _open_files()

    with pytest.raises(ValueError, match=r"^Could not open card\.png in attachments_dir: "):
        await tool(graph, folders.config, ["first.txt", "first.bin", NAME])

    assert graph.writes == []
    assert _open_files() == before


@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize("tool", UPLOADS)
async def test_a_cancelled_upload_leaves_no_file_open(folders, graph, tool):
    """Only the large files are held open while they upload, and a call that is
    cancelled part-way closes them."""
    if _open_files() is None:
        pytest.skip("this platform cannot count open files")
    folders.stage(LARGE)
    (folders.inside / "first.txt").write_bytes(b"first")
    (folders.inside / "first.bin").write_bytes(LARGE)
    uploading = asyncio.Event()

    async def never_answers(request: httpx.Request) -> httpx.Response:
        uploading.set()
        await asyncio.sleep(60)
        return httpx.Response(500)

    graph.uploads_are_answered_by(never_answers)
    before = _open_files()

    call = asyncio.ensure_future(tool(graph, folders.config, ["first.txt", "first.bin", NAME]))
    await asyncio.wait_for(uploading.wait(), 5)
    assert _open_files() == before + 2
    call.cancel()
    with pytest.raises(asyncio.CancelledError):
        await call

    assert _open_files() == before


@pytest.mark.usefixtures("way", "limits")
@pytest.mark.parametrize("tool", UPLOADS)
async def test_an_upload_graph_refuses_leaves_no_file_open(folders, graph, tool):
    folders.stage(LARGE)
    (folders.inside / "first.bin").write_bytes(LARGE)
    graph.uploads_are_answered_by(lambda request: httpx.Response(500))
    before = _open_files()

    with pytest.raises(Exception, match="500|InternalServerError|Internal Server Error"):
        await tool(graph, folders.config, ["first.bin", NAME])

    assert _open_files() == before


# ── what open_attachment refuses on its own ────────────────────────────


def _config(attachments_dir: str | Path, file_root: str | None = None) -> Config:
    """Settings for ``attachments_dir``; with ``file_root``, as the environment narrows them."""
    config = Config(client_id="test", attachments_dir=str(attachments_dir))
    config._attachments_file_root = file_root
    return config


def _open(path: str, attachments_dir: str | Path, file_root: str | None = None) -> bytes:
    """Check ``path`` and read it the way a tool does."""
    config = _config(attachments_dir, file_root)
    resolved = resolve_attachment_path(path, config.attachments_dir, file_root=file_root)
    with mail_attachments.open_attachment(resolved, config) as f:
        return f.read()


@pytest.mark.usefixtures("way")
@pytest.mark.parametrize("path", ["sub", ".", "sub/missing.png"])
def test_a_folder_or_a_missing_file_is_refused_without_an_open_file_left(folders, path):
    folders.stage(SMALL)
    before = _open_files()

    with pytest.raises(ValueError, match="^Could not open .* in attachments_dir: "):
        _open(path, folders.inside)

    assert _open_files() == before


@pytest.mark.usefixtures("way")
def test_a_path_checked_against_another_folder_is_refused(folders):
    folders.stage(SMALL)
    checked_elsewhere = resolve_attachment_path(NAME, str(folders.outside))

    with pytest.raises(ValueError, match="^Could not open card.png in attachments_dir: "):
        mail_attachments.open_attachment(checked_elsewhere, folders.config)


@pytest.mark.usefixtures("way")
@pytest.mark.parametrize("up", ["sub/../../outside/sub/card.png", "sub/../sub/card.png"])
def test_a_path_that_goes_up_is_refused(folders, up):
    """Whatever it is given, the open goes down from the folder and never up."""
    folders.stage(SMALL)
    path = os.path.join(str(folders.inside.resolve()), *up.split("/"))
    assert Path(path).read_bytes() in (SMALL, ELSEWHERE[SMALL])
    before = _open_files()

    with pytest.raises(
        ValueError,
        match=r"^Could not open card\.png in attachments_dir: its path was not checked",
    ):
        mail_attachments.open_attachment(path, folders.config)

    assert _open_files() == before


@pytest.mark.usefixtures("way")
@pytest.mark.parametrize("busy_for", [2, 99], ids=["let go of", "still held"])
def test_a_file_another_program_holds_is_tried_again_briefly(folders, monkeypatch, busy_for):
    """An open that never waits can be told the file is busy. It is tried again a few
    times, and a file still held is reported as in use."""
    folders.stage(SMALL)
    real, tries = os.open, []

    def held(path, flags, *args, **kwargs):
        if os.path.basename(os.fspath(path)) == "card.png":
            tries.append(path)
            if len(tries) <= busy_for:
                raise BlockingIOError(errno.EAGAIN, os.strerror(errno.EAGAIN))
        return real(path, flags, *args, **kwargs)

    monkeypatch.setattr(os, "open", held)
    before = _open_files()
    started = time.monotonic()

    if busy_for == 2:
        assert _open(NAME, folders.inside) == SMALL
    else:
        with pytest.raises(
            ValueError,
            match=r"^Could not open card\.png in attachments_dir: another program is using "
            r"it, so try again\.$",
        ):
            _open(NAME, folders.inside)
        assert len(tries) == 1 + len(mail_attachments._BUSY_WAITS)

    assert time.monotonic() - started < 1, "the open held everything else up"
    assert _open_files() == before


@pytest.mark.usefixtures("way")
def test_a_pipe_is_refused_at_once(folders):
    if not hasattr(os, "mkfifo"):
        pytest.skip("this platform has no named pipes in a folder")
    folders.pipe_nobody_writes_to(folders.inside / "pipe")
    started = time.monotonic()

    with pytest.raises(ValueError, match="Could not open pipe in attachments_dir: "):
        mail_attachments.open_attachment(str(folders.inside.resolve() / "pipe"), folders.config)

    assert time.monotonic() - started < 1.5


def test_every_step_down_is_one_name_opened_from_the_folder_above(folders, monkeypatch):
    if os.open not in os.supports_dir_fd:
        pytest.skip("this platform has no folder-relative open")
    (folders.inside / "sub" / "deeper").mkdir()
    (folders.inside / "sub" / "deeper" / "note.txt").write_bytes(b"note")
    steps, real = [], os.open

    def spy(path, flags, *args, **kwargs):
        steps.append((path, flags, kwargs.get("dir_fd")))
        return real(path, flags, *args, **kwargs)

    resolved = resolve_attachment_path("sub/deeper/note.txt", str(folders.inside))
    monkeypatch.setattr(os, "open", spy)
    with mail_attachments.open_attachment(resolved, folders.config) as f:
        assert f.read() == b"note"

    assert [path for path, _, _ in steps[1:]] == ["sub", "deeper", "note.txt"]
    assert all(folder is not None for _, _, folder in steps[1:])
    assert all(flags & os.O_NOFOLLOW for _, flags, _ in steps)


@pytest.mark.parametrize("way", [AFTER_OPENING], indirect=True)
def test_the_check_after_opening_compares_the_open_file_with_the_one_at_the_path(
    folders, monkeypatch, way
):
    """The open file is compared with the file at the path, not only the path with itself."""
    folders.stage(SMALL)
    resolved = resolve_attachment_path(NAME, str(folders.inside))
    folders.folder_becomes_a_link()
    real = os.open

    def open_then_put_back(path, flags, *args, **kwargs):
        fd = real(path, flags, *args, **kwargs)
        (folders.inside / "sub").unlink()
        (folders.inside / "sub.was").rename(folders.inside / "sub")
        return fd

    monkeypatch.setattr(os, "open", open_then_put_back)
    before = _open_files()

    with pytest.raises(ValueError, match="^Could not open card.png in attachments_dir: "):
        mail_attachments.open_attachment(resolved, folders.config)

    monkeypatch.undo()
    assert _open_files() == before


@pytest.mark.parametrize(
    ("as_windows_gives_it", "as_checked"),
    [
        ("\\\\?\\C:\\Users\\someone\\files\\card.png", "C:\\Users\\someone\\files\\card.png"),
        ("\\\\?\\UNC\\server\\share\\card.png", "\\\\server\\share\\card.png"),
        ("C:\\files\\card.png", "C:\\files\\card.png"),
        ("/home/someone/files/card.png", "/home/someone/files/card.png"),
    ],
)
def test_the_open_files_path_is_compared_without_the_long_path_prefix(
    as_windows_gives_it, as_checked
):
    assert mail_attachments._without_long_prefix(as_windows_gives_it) == as_checked


class WindowsCall:
    """A fake of the call to Windows: ``gives`` is its answer for any open file, and None
    is a drive the call does not work on."""

    def __init__(self, monkeypatch):
        self.gives: str | None = None
        self.asked: list[tuple[int, int, int]] = []

        def call(handle, buffer, size, flags):
            self.asked.append((handle, size, flags))
            if self.gives is None:
                return 0
            if len(self.gives) >= size:
                return len(self.gives) + 1
            buffer.value = self.gives
            return len(self.gives)

        kernel32 = types.SimpleNamespace(GetFinalPathNameByHandleW=call)
        handles = types.SimpleNamespace(get_osfhandle=lambda fd: 1000 + fd)
        monkeypatch.setattr(ctypes, "WinDLL", lambda name, **_: kernel32, raising=False)
        monkeypatch.setitem(sys.modules, "msvcrt", handles)
        monkeypatch.setattr(mail_attachments, "_OPENS_STEPWISE", False)


@pytest.fixture
def windows(monkeypatch):
    return WindowsCall(monkeypatch)


def test_the_path_windows_gives_for_the_open_file_must_be_the_checked_path(folders, windows):
    folders.stage(SMALL)
    resolved = resolve_attachment_path(NAME, str(folders.inside))
    before = _open_files()

    windows.gives = "\\\\?\\" + resolved
    with mail_attachments.open_attachment(resolved, folders.config) as f:
        assert f.read() == SMALL

    windows.gives = "\\\\?\\" + str(folders.outside.resolve() / "sub" / "card.png")
    with pytest.raises(ValueError, match=r"^Could not open card\.png in attachments_dir: "):
        mail_attachments.open_attachment(resolved, folders.config)

    assert _open_files() == before


def test_a_drive_windows_gives_no_path_for_still_has_its_files_opened(folders, windows):
    """The call failing is not a refusal: the path must then resolve to itself."""
    folders.stage(SMALL)
    resolved = resolve_attachment_path(NAME, str(folders.inside))

    windows.gives = None
    with mail_attachments.open_attachment(resolved, folders.config) as f:
        assert f.read() == SMALL
    assert windows.asked

    folders.folder_becomes_a_link()
    with pytest.raises(ValueError, match=r"^Could not open card\.png in attachments_dir: "):
        mail_attachments.open_attachment(resolved, folders.config)


def test_windows_is_asked_about_the_open_file_and_a_long_answer_is_read_whole(folders, windows):
    folders.stage(SMALL)
    windows.gives = "\\\\?\\C:\\" + "\\".join(["a folder with a long name"] * 30) + "\\card.png"
    fd = os.open(folders.file, os.O_RDONLY)
    try:
        assert mail_attachments._path_of_open_file(fd) == windows.gives
    finally:
        os.close(fd)

    assert windows.asked == [(1000 + fd, 512, 0), (1000 + fd, len(windows.gives) + 2, 0)]


@pytest.mark.skipif(os.name != "nt", reason="asks Windows itself")
@pytest.mark.parametrize("name", [NAME, "résumé – 履歴書.txt", "SUB/CARD.PNG"])
def test_windows_gives_an_open_files_path_as_the_check_spells_it(folders, name):
    """The call itself, on the drive the tests run on: it answers, and an ordinary file
    is the file its check named."""
    folders.stage(SMALL)
    (folders.inside / "résumé – 履歴書.txt").write_bytes(SMALL)
    resolved = resolve_attachment_path(name, str(folders.inside))
    fd = os.open(resolved, os.O_RDONLY)
    try:
        opened = mail_attachments._path_of_open_file(fd)
    finally:
        os.close(fd)

    assert opened is not None
    assert Path(mail_attachments._without_long_prefix(opened)) == Path(resolved)
    assert _open(name, folders.inside) == SMALL


@pytest.mark.skipif(os.name == "nt", reason="the call is Windows' own")
def test_off_windows_there_is_no_path_for_an_open_file_and_no_error(folders):
    folders.stage(SMALL)
    fd = os.open(folders.file, os.O_RDONLY)
    try:
        assert mail_attachments._path_of_open_file(fd) is None
    finally:
        os.close(fd)


def test_the_check_after_opening_is_what_runs_without_a_folder_relative_open(folders, monkeypatch):
    folders.stage(SMALL)
    monkeypatch.setattr(mail_attachments, "_OPENS_STEPWISE", False)
    real = os.open

    def spy(path, flags, *args, **kwargs):
        assert "dir_fd" not in kwargs
        return real(path, flags, *args, **kwargs)

    monkeypatch.setattr(os, "open", spy)

    assert _open(NAME, folders.inside) == SMALL


# ── what keeps working ─────────────────────────────────────────────────


@pytest.mark.usefixtures("way")
@pytest.mark.parametrize(
    "name", ["plain.txt", "two words.txt", "résumé – 履歴書.txt", "sub/in a folder.txt"]
)
@pytest.mark.parametrize("named", ["relative", "absolute", "home"])
def test_a_file_in_the_folder_is_read(folders, monkeypatch, name, named):
    (folders.inside / name).write_bytes(b"content of " + name.encode())
    attachments_dir = str(folders.inside)
    if named == "home":
        monkeypatch.setenv("HOME", str(folders.inside.parent))
        monkeypatch.setenv("USERPROFILE", str(folders.inside.parent))
        attachments_dir = "~/attachments"
    path = name if named == "relative" else f"{attachments_dir}/{name}"

    assert _open(path, attachments_dir) == b"content of " + name.encode()


@pytest.mark.usefixtures("way")
@pytest.mark.parametrize("link", ["file", "folder"])
def test_a_link_in_the_folder_to_something_in_the_folder_is_read(folders, link):
    """The check resolves the link, and the resolved path is what gets opened."""
    folders.stage(SMALL)
    if link == "file":
        _symlink(folders.file, folders.inside / "shortcut.png")
        path = "shortcut.png"
    else:
        _symlink(folders.inside / "sub", folders.inside / "also")
        path = "also/card.png"

    assert _open(path, folders.inside) == SMALL


@pytest.mark.usefixtures("way")
async def test_a_tool_attaches_a_link_that_stays_in_the_folder(folders, graph):
    folders.stage(SMALL)
    _symlink(folders.file, folders.inside / "shortcut.png")

    result = await to_draft(graph, folders.config, ["shortcut.png"])

    assert result["status"] == "attached"
    assert graph.bodies == [SMALL]


@pytest.mark.usefixtures("way")
def test_an_attachments_folder_reached_through_a_link_is_read(folders, tmp_path):
    folders.stage(SMALL)
    _symlink(folders.inside, tmp_path / "via")

    assert _open(NAME, tmp_path / "via") == SMALL
    assert _open(str(tmp_path / "via" / NAME), tmp_path / "via") == SMALL


@pytest.mark.usefixtures("way")
def test_a_narrowed_folder_is_read_from_the_configured_root_down(folders):
    folders.stage(SMALL)
    root = str(folders.inside.resolve())

    assert _open("card.png", folders.inside / "sub", file_root=root) == SMALL


def test_a_narrowed_folder_is_reached_from_the_configured_root_one_name_at_a_time(
    folders, monkeypatch
):
    if os.open not in os.supports_dir_fd:
        pytest.skip("this platform has no folder-relative open")
    folders.stage(SMALL)
    root = str(folders.inside.resolve())
    config = _config(folders.inside / "sub", root)
    resolved = resolve_attachment_path("card.png", config.attachments_dir, file_root=root)
    steps, real = [], os.open

    def spy(path, flags, *args, **kwargs):
        steps.append(os.fspath(path))
        return real(path, flags, *args, **kwargs)

    monkeypatch.setattr(os, "open", spy)
    mail_attachments.open_attachment(resolved, config).close()

    assert steps == [root, "sub", "card.png"]


@pytest.mark.usefixtures("way")
@pytest.mark.parametrize("target", ["outside the root", "inside the root"])
def test_a_narrowed_folder_that_became_a_link_after_the_check_is_refused(folders, target):
    folders.stage(SMALL)
    root, narrowed = str(folders.inside.resolve()), folders.inside / "sub"
    resolved = resolve_attachment_path("card.png", str(narrowed), file_root=root)
    narrowed.rename(folders.inside / "moved")
    elsewhere = folders.outside if target.startswith("outside") else folders.inside
    _symlink(elsewhere / ("sub" if elsewhere is folders.outside else "moved"), narrowed)

    with pytest.raises(ValueError, match="^Could not open card.png in attachments_dir: "):
        mail_attachments.open_attachment(resolved, _config(narrowed, root))


@pytest.mark.usefixtures("way")
def test_a_folder_that_can_be_passed_through_but_not_listed_is_read(folders):
    if os.name == "nt" or os.geteuid() == 0:
        pytest.skip("folder permissions do not apply here")
    folders.stage(SMALL)
    (folders.inside / "sub").chmod(0o300)
    try:
        assert _open(NAME, folders.inside) == SMALL
    finally:
        (folders.inside / "sub").chmod(0o700)
