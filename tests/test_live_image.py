"""The live-tests image takes only what it needs from the checkout.

``scripts/live-tests.sh`` builds ``docker/live-tests.Dockerfile`` from the working
tree, which can hold files that must never leave it: the registry publishing
tokens ``.gitignore`` names, an env file, ``.git``, other worktrees. Two
allow-lists keep them out, and these tests keep the two in step: the ignore file
starts by excluding everything and re-includes by name, and the Dockerfile copies
by name.

The matcher below is a simplified reading of Docker's ignore rules (last matching
line wins; a pattern also matches everything under a directory it matches), which
is all these plain patterns need.

The three files read here (the Dockerfile, its ignore file and ``.gitignore``) are
not copied into the image, so the offline suite run inside it has nothing to check.
There, and only there, these tests skip: see ``_inside_the_image``. Anywhere else a
missing file fails them.
"""

from __future__ import annotations

import fnmatch
import os
import re
import sys
from pathlib import Path

import pytest

REPO = Path(__file__).resolve().parent.parent
DOCKERFILE = REPO / "docker" / "live-tests.Dockerfile"
IGNORE = REPO / "docker" / "live-tests.Dockerfile.dockerignore"
# The Dockerfile sets this, and nothing else does.
IMAGE_MARKER = "OUTLOOK_MCP_LIVE_TESTS_IMAGE"


def _inside_the_image() -> bool:
    """True in a container made from the live-tests image, and nowhere else.

    Two things together: the variable the Dockerfile sets, and no ``.git`` beside
    the tests, which the image never has (the ignore file keeps it out) and a
    checkout always has, in CI too. So the variable set by hand in a checkout
    changes nothing there.
    """
    return os.environ.get(IMAGE_MARKER) == "1" and not (REPO / ".git").exists()


def _build_file(path: Path) -> str:
    """The text of one of the image's build files; a skip where the image left it out."""
    if not path.exists() and _inside_the_image():
        pytest.skip(
            f"{path.name} is not copied into the live-tests image, and this run is inside "
            f"it ({IMAGE_MARKER}=1, no .git). A checkout and CI check it."
        )
    return path.read_text("utf-8")


def _rules() -> list[str]:
    return [
        line.strip()
        for line in _build_file(IGNORE).splitlines()
        if line.strip() and not line.lstrip().startswith("#")
    ]


def _matches(pattern: str, path: str) -> bool:
    pattern = pattern.strip("/")
    parts = path.split("/")
    if pattern.startswith("**/"):
        return any(_matches(pattern[3:], "/".join(parts[i:])) for i in range(len(parts)))
    return any(fnmatch.fnmatchcase("/".join(parts[:i]), pattern) for i in range(1, len(parts) + 1))


def _in_context(path: str) -> bool:
    included = True
    for rule in _rules():
        negated = rule.startswith("!")
        if _matches(rule.lstrip("!"), path):
            included = negated
    return included


def _reincluded() -> set[str]:
    return {rule[1:].strip("/") for rule in _rules() if rule.startswith("!")}


def _copied() -> set[str]:
    sources: set[str] = set()
    for line in _build_file(DOCKERFILE).splitlines():
        found = re.match(r"\s*COPY\s+(?!--from)(.+)$", line)
        if found:
            *names, _destination = found.group(1).split()
            sources |= {n.strip("/") for n in names}
    return sources


def test_the_ignore_file_starts_by_excluding_everything():
    assert _rules()[0] == "*"


def test_the_image_copies_by_name_and_never_the_whole_checkout():
    assert "." not in _copied()
    assert _copied() <= _reincluded(), _copied() - _reincluded()


def test_nothing_the_repo_keeps_out_of_git_is_let_back_in():
    ignored = [
        line.strip().strip("/")
        for line in _build_file(REPO / ".gitignore").splitlines()
        if line.strip() and not line.startswith("#")
    ]
    clashes = {
        (name, pattern)
        for name in _reincluded()
        for pattern in ignored
        if fnmatch.fnmatchcase(name, pattern)
    }
    assert not clashes


def test_secrets_and_checkout_state_stay_out_of_the_build():
    for path in (
        ".mcpregistry_github_token",
        ".mcpregistry_registry_token",
        ".env",
        "live-tests.env",
        "tests/.env",
        "scripts/live-tests.env",
        "tests/.mcpregistry_x",
        ".git/config",
        ".worktrees/other/tests/conftest.py",
        ".venv/bin/python",
        "dist/outlook_graph_mcp-1.0.0.tar.gz",
        "agent/MISSION.md",
        "src/outlook_mcp/__pycache__/server.cpython-313.pyc",
    ):
        assert not _in_context(path), path


def test_what_the_image_needs_is_in_the_build():
    for path in (
        "pyproject.toml",
        "uv.lock",
        "src/outlook_mcp/server.py",
        "tests/conftest.py",
        "scripts/preflight.py",
        ".github/workflows/ci.yml",
        "CHANGELOG.md",
        "server.json",
    ):
        assert _in_context(path), path


# ── skipping inside the image, and only there ──────────────────────────


@pytest.fixture
def place(tmp_path, monkeypatch):
    """Stand these tests in a folder of their own: ``place(image=..., git=...)``."""

    def stand(*, image: bool, git: bool) -> Path:
        monkeypatch.setattr(sys.modules[__name__], "REPO", tmp_path)
        if image:
            monkeypatch.setenv(IMAGE_MARKER, "1")
        else:
            monkeypatch.delenv(IMAGE_MARKER, raising=False)
        if git:
            (tmp_path / ".git").write_text("gitdir: elsewhere\n")
        return tmp_path

    return stand


def _read_or_fail(path: Path) -> str:
    """``_build_file`` with a skip made a failure: left alone, a skip raised inside one
    of the tests below would only mark that test skipped, and the run would pass."""
    try:
        return _build_file(path)
    except pytest.skip.Exception:
        pytest.fail(f"{path.name} was skipped where it should be read, or fail as missing")


def test_a_missing_build_file_skips_inside_the_image(place):
    missing = place(image=True, git=False) / "live-tests.Dockerfile"

    with pytest.raises(pytest.skip.Exception, match="not copied into the live-tests image"):
        _build_file(missing)


@pytest.mark.parametrize(
    ("image", "git"),
    [(False, True), (False, False), (True, True)],
    ids=["a checkout", "an unpacked source archive", "a checkout with the variable set by hand"],
)
def test_a_missing_build_file_fails_everywhere_else(place, image, git):
    missing = place(image=image, git=git) / "live-tests.Dockerfile"

    with pytest.raises(FileNotFoundError):
        _read_or_fail(missing)


def test_a_build_file_that_is_there_is_read_inside_the_image_too(place):
    there = place(image=True, git=False) / "live-tests.Dockerfile"
    there.write_text("FROM scratch\n", "utf-8")

    assert _read_or_fail(there) == "FROM scratch\n"


def test_the_dockerfile_sets_the_marker_and_nothing_else_in_the_repo_names_it():
    """Workflows, build files, scripts, the package, the tests and their set-up, and the
    files at the top of the repo: none may name the variable, so none can set it.
    Prose (``.md``) may explain it."""
    assert re.search(rf"^ENV {IMAGE_MARKER}=1$", _build_file(DOCKERFILE), re.MULTILINE)
    may_name_it = {"docker/live-tests.Dockerfile", "tests/test_live_image.py"}
    files = [path for path in REPO.iterdir() if not path.name.startswith(".")]
    for folder in (".github", "docker", "scripts", "src", "tests"):
        files += (REPO / folder).rglob("*")
    elsewhere = sorted(
        path.relative_to(REPO).as_posix()
        for path in files
        if path.is_file()
        and path.suffix not in {".md", ".pyc"}
        and IMAGE_MARKER in path.read_text("utf-8", errors="replace")
    )
    assert [name for name in elsewhere if name not in may_name_it] == []
