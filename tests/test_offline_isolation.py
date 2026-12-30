"""The offline suite's isolation and guard (#267) — see "Offline isolation" in conftest.py.

Each breach here is deliberate, and harmless if the guard were broken: a credential
that is never used; cache stores whose construction never reads the Keychain item
(azure-identity and msal_extensions read it on first use, which never comes); a
lookup of a `.invalid` name; sockets aimed at documentation-only addresses
(RFC 5737 / RFC 3849) or at loopback.
"""

import json
import os
import re
import socket
import subprocess
import sys
from pathlib import Path
from unittest.mock import MagicMock

import msal
import msal_extensions
import pytest
from azure.identity import DeviceCodeCredential, TokenCachePersistenceOptions
from azure.identity._persistent_cache import _load_persistent_cache
from msal_extensions.persistence import BasePersistence

from tests import conftest
from tests.conftest import (
    CONFIG_DIR_ENV,
    LIVE_MARKERS,
    PROXY_VARIABLES,
    TOKEN_CACHE_STORES,
    expect_breach,
    hold_breaches_against,
    is_loopback,
    is_offline,
    needs_dns,
    real_keychain_allowed,
    selects_a_live_tier,
)
from tests.live_guard import OWN_MAILBOX_ENV

CLIENT_ID = "00000000-0000-0000-0000-000000000000"
REAL_SETTINGS = os.path.realpath(os.path.expanduser("~/.outlook-mcp"))
REAL_HOME = os.path.realpath(os.path.expanduser("~"))  # read at import, before any test
REPO = Path(__file__).resolve().parents[1]


# ── The guard fires ──────────────────────────────────────────────────────


def test_building_a_real_credential_fails_the_test():
    with expect_breach() as caught:
        DeviceCodeCredential(client_id=CLIENT_ID)
    assert "DeviceCodeCredential" in str(caught.value)


@pytest.mark.real_credential
def test_a_test_marked_real_credential_may_build_one_and_nothing_more():
    credential = DeviceCodeCredential(client_id=CLIENT_ID, authority="https://127.0.0.1:9")
    with expect_breach():
        credential._get_app()  # the MSAL client is still refused


def test_building_an_msal_client_fails_the_test():
    with expect_breach() as caught:
        msal.PublicClientApplication(
            CLIENT_ID,
            authority="https://127.0.0.1:9/consumers",
            validate_authority=False,
            instance_discovery=False,
        )
    assert "MSAL client" in str(caught.value)


def test_azure_identitys_own_route_to_the_token_cache_fails_the_test():
    """The route the lifespan took: azure-identity opening its persistent cache."""
    options = TokenCachePersistenceOptions(name="outlook-mcp-offline-guard-test")
    with expect_breach() as caught:
        _load_persistent_cache(options, False)
    assert "token cache" in str(caught.value)


@pytest.mark.parametrize("store", ["FilePersistence", "KeychainPersistence"])
def test_opening_a_token_cache_store_fails_the_test(tmp_path, store):
    with expect_breach():
        getattr(msal_extensions, store)(str(tmp_path / "cache"))


def test_every_token_cache_store_msal_extensions_offers_is_guarded():
    stores = {
        name
        for name, value in vars(msal_extensions).items()
        if isinstance(value, type) and issubclass(value, BasePersistence)
    } - {"BasePersistence"}
    assert stores == set(TOKEN_CACHE_STORES)


@pytest.mark.parametrize(
    ("family", "address"),
    [(socket.AF_INET, ("192.0.2.1", 9)), (socket.AF_INET6, ("2001:db8::1", 9, 0, 0))],
)
@pytest.mark.parametrize("method", ["connect", "connect_ex"])
def test_a_connection_off_this_machine_fails_the_test(family, address, method):
    try:
        sock = socket.socket(family, socket.SOCK_STREAM)
    except OSError:
        pytest.skip("no IPv6 on this host")
    with sock:
        sock.settimeout(0.05)
        with expect_breach() as caught:
            getattr(sock, method)(address)
    assert address[0] in str(caught.value)


def test_a_datagram_off_this_machine_fails_the_test():
    with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock, expect_breach() as caught:
        sock.sendto(b"x", ("192.0.2.1", 9))
    assert "192.0.2.1" in str(caught.value)


def test_a_dns_lookup_fails_the_test():
    with expect_breach() as caught:
        socket.getaddrinfo("outlook-mcp-offline-guard-test.invalid", 443)
    assert ".invalid" in str(caught.value)


def test_a_lookup_that_never_reaches_dns_is_allowed():
    assert socket.getaddrinfo("127.0.0.1", 9, type=socket.SOCK_STREAM)
    assert socket.getaddrinfo("localhost", 9, type=socket.SOCK_STREAM)


@pytest.mark.parametrize(
    ("host", "dns"),
    [
        (None, False),
        ("", False),
        ("localhost", False),
        ("127.0.0.1", False),
        ("192.0.2.1", False),
        ("::1", False),
        ("fe80::1%lo0", False),
        (b"login.microsoftonline.com", True),
        ("login.microsoftonline.com", True),
        ("example.invalid", True),
    ],
)
def test_what_needs_dns(host, dns):
    assert needs_dns(host) is dns


def test_a_loopback_connection_is_allowed():
    with socket.socket() as server, socket.socket() as client:
        server.bind(("127.0.0.1", 0))
        server.listen(1)
        client.connect(server.getsockname())
        server.accept()[0].close()


@pytest.mark.parametrize(
    ("host", "loopback"),
    [
        ("localhost", True),
        ("127.0.0.1", True),
        ("127.0.0.2", True),
        ("::1", True),
        ("::1%lo0", True),
        ("::ffff:127.0.0.1", True),
        ("0.0.0.0", False),
        ("192.0.2.1", False),
        ("::ffff:192.0.2.1", False),
        ("login.microsoftonline.com", False),
    ],
)
def test_what_counts_as_loopback(host, loopback):
    assert is_loopback(host) is loopback


# ── The macOS Keychain (#244) ────────────────────────────────────────────


def test_the_mac_carry_over_is_off_unless_a_test_asks_for_a_keychain():
    from outlook_mcp import _mac_signin

    assert _mac_signin.on_a_mac() is False


@pytest.mark.skipif(sys.platform != "darwin", reason="msal_extensions.osx loads only on macOS")
def test_on_a_mac_every_call_into_the_keychain_is_replaced():
    """Called with no arguments: the real functions would refuse that before doing anything."""
    import msal_extensions.osx as osx

    calls = [getattr(osx.Keychain, name) for name in ("__enter__", "get_generic_password")]
    calls.append(osx.Keychain.set_generic_password)
    calls += [value for name, value in vars(osx).items() if name.startswith("_SECURITY_KEYCHAIN")]
    assert len(calls) >= 8  # the three methods, and each Security function the module binds
    for call in calls:
        with expect_breach() as caught:
            call()
        assert "Keychain" in str(caught.value)


@pytest.mark.fake_keychain
def test_a_fake_keychain_test_gets_a_keychain_and_a_home_of_its_own():
    home = os.path.expanduser("~")
    assert os.path.realpath(home) != REAL_HOME
    assert os.listdir(home) == []

    store = msal_extensions.KeychainPersistence(
        os.path.join(home, ".IdentityService", "cache"), "a service", "an account"
    )
    store.save("made up")

    assert store.load() == "made up"
    assert sys.modules["msal_extensions.osx"].store.items == {
        ("a service", "an account"): "made up"
    }


@pytest.mark.fake_keychain
def test_a_fake_keychain_test_has_the_real_calls_replaced_too():
    if sys.platform != "darwin":
        pytest.skip("msal_extensions.osx loads only on macOS")
    import importlib.util

    assert sys.modules["msal_extensions.osx"].__spec__ is None  # the stand-in
    spec = importlib.util.find_spec("msal_extensions.persistence")
    real = Path(spec.origin).with_name("osx.py")
    assert real.is_file()
    # The real module was loaded first, and what it calls the Keychain with is refused.
    assert msal_extensions.osx is not sys.modules["msal_extensions.osx"]
    with expect_breach():
        msal_extensions.osx.Keychain.get_generic_password()


@pytest.mark.fake_keychain
def test_a_fake_keychain_test_may_not_open_a_cache_file_outside_its_home(tmp_path):
    with expect_breach():
        msal_extensions.KeychainPersistence(str(tmp_path / "signal"), "a service", "an account")
    with expect_breach():
        msal_extensions.FilePersistence(str(tmp_path / "cache"))


@pytest.mark.fake_keychain
@pytest.mark.parametrize("store", ["LibsecretPersistence", "FilePersistenceWithDataProtection"])
def test_a_fake_keychain_test_may_open_no_other_store(store):
    with expect_breach():
        getattr(msal_extensions, store)(os.path.join(os.path.expanduser("~"), "cache"))


@pytest.mark.fake_keychain
def test_a_fake_keychain_test_still_has_no_network():
    with expect_breach():
        socket.getaddrinfo("outlook-mcp-offline-guard-test.invalid", 443)


HOSTED_MAC = ("darwin", dict(conftest.HOSTED_RUNNER))


def test_the_real_keychain_opens_for_a_hosted_mac_runner_that_asks(tmp_path):
    platform, environ = HOSTED_MAC
    assert real_keychain_allowed(environ, platform, str(tmp_path))


@pytest.mark.parametrize("name", sorted(conftest.HOSTED_RUNNER))
@pytest.mark.parametrize("value", [None, "", "0", "false", "self-hosted", "TRUE"])
def test_one_sign_of_a_hosted_runner_missing_keeps_the_real_keychain_shut(tmp_path, name, value):
    platform, environ = HOSTED_MAC
    environ = {key: held for key, held in environ.items() if key != name}
    if value is not None:
        environ[name] = value
    assert not real_keychain_allowed(environ, platform, str(tmp_path))


@pytest.mark.parametrize("platform", ["linux", "win32"])
def test_the_real_keychain_is_a_macs(tmp_path, platform):
    assert not real_keychain_allowed(HOSTED_MAC[1], platform, str(tmp_path))


@pytest.mark.parametrize("left_behind", [".IdentityService", ".outlook-mcp"])
def test_a_home_someone_signed_in_from_keeps_the_real_keychain_shut(tmp_path, left_behind):
    (tmp_path / left_behind).mkdir()
    platform, environ = HOSTED_MAC
    assert not real_keychain_allowed(environ, platform, str(tmp_path))


def test_the_computer_running_this_suite_is_not_let_through_by_accident():
    """True on a developer's Mac and in every CI job but the one that asks."""
    if os.environ.get(conftest.REAL_KEYCHAIN_ENV) == "1":
        pytest.skip("this job asked for the real Keychain")
    assert not real_keychain_allowed()
    assert conftest.real_keychain_run is False


def test_the_real_keychain_marker_alone_opens_nothing(monkeypatch):
    monkeypatch.setattr(conftest, "real_keychain_run", False)
    assert conftest._keychain_of(_Item("real_keychain")) == "refused"
    assert conftest._keychain_of(_Item()) == "refused"
    assert conftest._keychain_of(_Item("fake_keychain")) == "fake"

    monkeypatch.setattr(conftest, "real_keychain_run", True)
    assert conftest._keychain_of(_Item("real_keychain")) == "real"
    assert conftest._keychain_of(_Item()) == "refused"  # still only the test that is marked


# ── A breach fails the test even when the exception is swallowed ─────────


def test_a_swallowed_breach_is_still_recorded():
    try:
        DeviceCodeCredential(client_id=CLIENT_ID)
    except BaseException:  # what uvicorn's lifespan does
        pass
    assert conftest._breaches, "the report hook would have nothing to fail the test with"
    conftest._breaches.clear()


def test_expect_breach_forgives_only_its_own_breach():
    try:
        DeviceCodeCredential(client_id=CLIENT_ID)
    except BaseException:
        pass
    with expect_breach():
        msal.PublicClientApplication(CLIENT_ID, authority="https://127.0.0.1:9/consumers")
    assert len(conftest._breaches) == 1
    assert "DeviceCodeCredential" in conftest._breaches[0]
    conftest._breaches.clear()


def _report(outcome: str) -> pytest.TestReport:
    return pytest.TestReport("t.py::t", ("t.py", 0, "t"), {}, outcome, None, "call")


def test_a_phase_that_passed_despite_a_breach_is_failed_with_the_reason():
    report = _report("passed")
    hold_breaches_against(report, ["the reason", "the reason"], raised=False)
    assert report.failed
    assert report.longrepr == "the reason"


def test_a_phase_that_failed_for_another_reason_carries_the_breach_too():
    report = _report("failed")
    hold_breaches_against(report, ["the reason"], raised=False)
    assert report.sections == [("offline isolation (#267)", "the reason")]

    raised = _report("failed")
    hold_breaches_against(raised, ["the reason"], raised=True)
    assert raised.sections == []  # the failure already is the breach


# ── Only the offline tests are guarded; only offline runs move the directory ──


class _Item:
    def __init__(self, *markers: str) -> None:
        self._markers = markers

    def get_closest_marker(self, name: str):
        return name if name in self._markers else None


def test_the_live_tiers_are_left_alone():
    assert is_offline(_Item())
    assert is_offline(_Item("asyncio", "real_credential"))
    for marker in LIVE_MARKERS:
        assert not is_offline(_Item("asyncio", marker))


def _default_markexpr(request) -> str:
    addopts = request.config.getini("addopts")
    return addopts[addopts.index("-m") + 1]


def test_the_guard_exempts_exactly_the_tiers_the_default_run_deselects(request):
    assert set(re.findall(r"not (\w+)", _default_markexpr(request))) == set(LIVE_MARKERS)
    assert not selects_a_live_tier(_default_markexpr(request))


@pytest.mark.parametrize(
    ("markexpr", "live"),
    [
        ("", True),
        ("live", True),
        ("integration", True),
        ("live_write", True),
        ("live_send", True),
        ("live or integration", True),
        ("not live", True),  # still selects integration
        ("not integration and not live and not live_write", True),  # still selects live_send
        ("not integration and not live and not live_write and not live_send", False),
        ("not (integration or live or live_write or live_send)", False),
        ("asyncio", False),
        ("real_credential", False),
    ],
)
def test_which_runs_keep_the_real_settings_directory(markexpr, live):
    assert selects_a_live_tier(markexpr) is live


# ── An offline test has no settings directory but its own ────────────────


def test_conftest_names_the_packages_variable():
    from outlook_mcp import config

    assert CONFIG_DIR_ENV == config.CONFIG_DIR_ENV


def test_an_offline_test_sees_an_empty_settings_directory():
    from outlook_mcp import auth

    settings = Path(os.environ[CONFIG_DIR_ENV])
    assert settings.is_dir()
    assert not any(settings.iterdir())
    assert auth._auth_record_path().parent == settings
    assert auth._load_auth_record() is None
    assert not any(os.environ.get(name) for name in PROXY_VARIABLES)


def test_every_default_the_package_holds_points_at_the_tests_own_directory():
    from outlook_mcp import auth, cli, config, errors, server, validation

    here = os.environ[CONFIG_DIR_ENV]
    assert os.path.realpath(here) != REAL_SETTINGS
    for module in (config, auth, cli, server, validation):
        assert module.DEFAULT_CONFIG_DIR == here, module.__name__
    assert config.load_config.__defaults__ == (here,)
    assert config.save_config.__defaults__ == (here,)
    assert cli.load_config is config.load_config
    assert errors._config_dir() == here
    assert os.path.realpath(config.Config().attachments_dir) == os.path.realpath(
        os.path.join(here, "attachments")
    )


def test_an_offline_run_moves_the_settings_directory_before_anything_is_imported(request):
    if selects_a_live_tier(request.config.getoption("markexpr")):
        pytest.skip("this run selects a live tier, which needs the real settings directory")
    assert conftest.run_settings is not None
    assert os.path.realpath(conftest.run_settings) != REAL_SETTINGS


@pytest.mark.parametrize("attempt", [1, 2])
def test_nothing_a_test_writes_to_the_default_directory_outlives_it(attempt):
    from outlook_mcp import cli, config

    here = Path(os.environ[CONFIG_DIR_ENV])
    assert os.path.realpath(config.save_config.__defaults__[0]) == os.path.realpath(here)
    assert not any(here.iterdir()), "an earlier test's settings are still here"

    client_id = f"00000000-0000-0000-0000-00000000000{attempt}"
    config.save_config(config.Config(client_id=client_id))  # no directory given
    assert (here / "config.json").is_file()
    assert cli.load_config().client_id == client_id


async def test_the_real_lifespan_reaches_no_sign_in():
    """What every `Client(mcp)` test runs: the lifespan, unpatched by the test."""
    from outlook_mcp import server

    async with server.lifespan(MagicMock()) as state:
        assert state["auth"].credential is None


def test_a_child_process_inherits_the_empty_settings_directory():
    probe = (
        "from outlook_mcp import auth, config\n"
        "print(config.DEFAULT_CONFIG_DIR)\n"
        "print(auth._load_auth_record())\n"
    )
    out = subprocess.run(
        [sys.executable, "-c", probe], capture_output=True, text=True, check=True, timeout=60
    ).stdout.splitlines()
    assert out == [os.environ[CONFIG_DIR_ENV], "None"]


# ── The hooks, end to end, in a pytest of their own ──────────────────────

_CHILD_TESTS = """
import os

import pytest
from azure.identity import DeviceCodeCredential

# Imported during collection, as the real suite does: server.py reads the config
# at import to choose its tools.
from outlook_mcp import config, server

STAND_IN = os.environ["STAND_IN_REAL_SETTINGS"]
TOOLS = set(server.mcp._tool_manager._tools)


def test_offline_never_sees_the_real_directory_or_its_config():
    assert config.DEFAULT_CONFIG_DIR != STAND_IN
    assert "outlook_create_rule" not in TOOLS


def test_a_swallowed_breach_still_fails():
    try:
        DeviceCodeCredential(client_id="00000000-0000-0000-0000-000000000000")
    except BaseException:
        pass


@pytest.mark.live
def test_live_keeps_the_real_directory_and_runs_unguarded():
    assert config.DEFAULT_CONFIG_DIR == STAND_IN
    assert "outlook_create_rule" in TOOLS  # mailbox_settings_write, read at import
    DeviceCodeCredential(client_id="00000000-0000-0000-0000-000000000000")  # never used
"""


@pytest.fixture
def child_suite(tmp_path):
    """A throwaway pytest project using this conftest, and a stand-in for ~/.outlook-mcp.

    The stand-in's config turns on mailbox_settings_write, which adds the rules
    tools at import: what makes the real config visible in the tool surface.
    """
    stand_in = tmp_path / "stand-in-real-settings"
    stand_in.mkdir(mode=0o700)
    config_file = stand_in / "config.json"
    config_file.write_text(json.dumps({"mailbox_settings_write": True}), encoding="utf-8")
    config_file.chmod(0o600)

    project = tmp_path / "project"
    project.mkdir()
    (project / "conftest.py").write_text(
        "import os\n"
        "from tests.conftest import *  # noqa: F403 — the hooks under test\n"
        "import tests.conftest\n"
        "# Stands in for /me: the account the run is signed in as, when a test names one.\n"
        "if os.environ.get('CHILD_SIGNED_IN'):\n"
        "    tests.conftest._identity['who'] = os.environ['CHILD_SIGNED_IN']\n",
        encoding="utf-8",
    )
    markers = "".join(f"    {marker}: x\n" for marker in (*LIVE_MARKERS, "real_credential"))
    (project / "pytest.ini").write_text(f"[pytest]\nmarkers =\n{markers}", encoding="utf-8")
    (project / "test_hooks.py").write_text(_CHILD_TESTS, encoding="utf-8")

    # None of the live tiers' own settings (tests/live_guard.py) reach the child: each
    # run below says what it wants.
    env = {
        key: value
        for key, value in os.environ.items()
        if key != "OUTLOOK_MCP_TOOLSETS"
        and not key.startswith(("OUTLOOK_MCP_TEST_", "OUTLOOK_MCP_LIVE_"))
    }
    env.update(
        {
            CONFIG_DIR_ENV: str(stand_in),
            "STAND_IN_REAL_SETTINGS": os.path.abspath(stand_in),
            "PYTHONPATH": os.pathsep.join(filter(None, [str(REPO), env.get("PYTHONPATH")])),
            # The stand-in is "your own mailbox": the opt-in that lets the read-only
            # `live` tier run against it without naming a test account.
            OWN_MAILBOX_ENV: "1",
        }
    )

    def run(markexpr: str, **overrides: str | None) -> subprocess.CompletedProcess:
        child_env = dict(env)
        for key, value in overrides.items():
            if value is None:
                child_env.pop(key, None)
            else:
                child_env[key] = value
        return subprocess.run(
            [sys.executable, "-m", "pytest", "-p", "no:cacheprovider", "-rA", "-m", markexpr],
            cwd=project,
            env=child_env,
            capture_output=True,
            text=True,
            timeout=180,
        )

    return run


def test_an_offline_run_isolates_from_import_and_fails_a_swallowed_breach(child_suite):
    result = child_suite("not integration and not live and not live_write and not live_send")
    out = result.stdout
    assert "PASSED test_hooks.py::test_offline_never_sees_the_real_directory_or_its_config" in out
    assert "FAILED test_hooks.py::test_a_swallowed_breach_still_fails" in out
    assert "built a real DeviceCodeCredential" in out
    assert "1 failed, 1 passed, 1 deselected" in out, out


def test_a_live_run_keeps_the_real_directory_and_installs_no_guard(child_suite):
    result = child_suite("live")
    out = result.stdout
    assert "PASSED test_hooks.py::test_live_keeps_the_real_directory_and_runs_unguarded" in out
    assert "1 passed, 2 deselected" in out, out
    assert result.returncode == 0


def test_a_live_run_with_no_test_account_and_no_opt_in_is_refused_before_any_sign_in(
    child_suite,
):
    """Without a test account named or the own-mailbox opt-in, a live test does not
    start: it errors in setup, before a fixture could read a sign-in."""
    result = child_suite("live", **{OWN_MAILBOX_ENV: None})
    out = result.stdout
    assert "ERROR test_hooks.py::test_live_keeps_the_real_directory_and_runs_unguarded" in out
    assert "Refusing to run: no test account is named" in out, out
    assert result.returncode != 0


@pytest.mark.parametrize(
    ("signed_in", "allowed"),
    [("stranger@example.org", False), ("main-test@example.com", True)],
)
def test_a_live_run_checks_the_signed_in_account(child_suite, signed_in, allowed):
    """With test accounts named, the account the run is signed in as decides,
    through the same hook a real run uses (its /me lookup stood in for)."""
    result = child_suite(
        "live",
        **{
            OWN_MAILBOX_ENV: None,
            "OUTLOOK_MCP_TEST_ACCOUNT": "main-test@example.com",
            "OUTLOOK_MCP_TEST_PAIR": "pair-test@example.com",
            "CHILD_SIGNED_IN": signed_in,
        },
    )
    out = result.stdout
    if allowed:
        assert "PASSED test_hooks.py::test_live_keeps_the_real_directory" in out, out
    else:
        assert "ERROR test_hooks.py::test_live_keeps_the_real_directory" in out, out
        assert "is not one of the test accounts" in out
        assert signed_in not in out  # the refusal never prints the address
