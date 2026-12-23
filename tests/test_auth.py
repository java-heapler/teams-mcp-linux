"""Offline tests for sign-in, token storage and silent refresh. No Microsoft calls."""

from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

from teams_mcp.auth import (
    SCOPES,
    AuthConfig,
    AuthError,
    MsalAuthenticator,
    SecretToolStore,
    StaticToken,
    TokenProvider,
    build_token_provider,
)


class MemoryStore:
    def __init__(self, value: str | None = None) -> None:
        self.value = value
        self.saved: list[str] = []

    def load(self) -> str | None:
        return self.value

    def save(self, secret: str) -> None:
        self.saved.append(secret)
        self.value = secret


class FakeAuthenticator:
    def __init__(self, result: dict[str, Any] | None = None) -> None:
        self.result = result or {"access_token": "at-1", "refresh_token": "rt-2"}
        self.refreshed: list[tuple[str, list[str]]] = []
        self.flows: list[dict[str, Any]] = []

    def start_device_flow(self, scopes: list[str]) -> dict[str, Any]:
        return {"user_code": "ABC", "message": "Open the page and enter ABC", "scopes": scopes}

    def finish_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
        self.flows.append(flow)
        return self.result

    def refresh(self, refresh_token: str, scopes: list[str]) -> dict[str, Any]:
        self.refreshed.append((refresh_token, scopes))
        return self.result


# --- config -----------------------------------------------------------------


def test_config_reads_env_names_first(tmp_path: Path) -> None:
    env = {"TEAMS_CLIENT_ID": "cid", "TEAMS_TENANT_ID": "contoso", "XDG_CONFIG_HOME": str(tmp_path)}
    assert AuthConfig.load(env) == AuthConfig("cid", "contoso")


def test_config_falls_back_to_file_then_default_tenant(tmp_path: Path) -> None:
    folder = tmp_path / "teams-mcp"
    folder.mkdir()
    (folder / "config.json").write_text(json.dumps({"client_id": "file-cid"}))
    assert AuthConfig.load({"XDG_CONFIG_HOME": str(tmp_path)}) == AuthConfig("file-cid", "organizations")


def test_config_without_client_id_names_what_to_set(tmp_path: Path) -> None:
    with pytest.raises(AuthError, match="TEAMS_CLIENT_ID"):
        AuthConfig.load({"XDG_CONFIG_HOME": str(tmp_path)})


# --- token provider ------------------------------------------------------------


def test_refresh_is_silent_and_rotates_the_stored_refresh_token() -> None:
    store, auth = MemoryStore("rt-1"), FakeAuthenticator()
    provider = TokenProvider(store, auth)

    assert provider.access_token() == "at-1"
    assert provider.access_token() == "at-1"  # cached for the process
    assert auth.refreshed == [("rt-1", SCOPES)]
    assert store.saved == ["rt-2"]


def test_no_stored_refresh_token_asks_for_login() -> None:
    with pytest.raises(AuthError, match="teams auth login"):
        TokenProvider(MemoryStore(None), FakeAuthenticator()).access_token()


def test_refresh_failure_is_reported_without_storing() -> None:
    store = MemoryStore("rt-1")
    auth = FakeAuthenticator({"error": "invalid_grant", "error_description": "expired"})
    with pytest.raises(AuthError, match="expired"):
        TokenProvider(store, auth).access_token()
    assert store.saved == []


def test_login_shows_device_code_and_stores_refresh_token() -> None:
    store, auth = MemoryStore(), FakeAuthenticator()
    shown: list[str] = []

    TokenProvider(store, auth).login(shown.append)

    assert shown == ["Open the page and enter ABC"]
    assert auth.flows and auth.flows[0]["user_code"] == "ABC"
    assert store.saved == ["rt-2"]


def test_login_fails_clearly_when_device_flow_cannot_start() -> None:
    class NoFlow(FakeAuthenticator):
        def start_device_flow(self, scopes: list[str]) -> dict[str, Any]:
            return {"error": "invalid_client", "error_description": "bad app"}

    with pytest.raises(AuthError, match="bad app"):
        TokenProvider(MemoryStore(), NoFlow()).login(lambda _: None)


def test_login_without_refresh_token_is_an_error() -> None:
    auth = FakeAuthenticator({"access_token": "at"})
    with pytest.raises(AuthError, match="refresh token"):
        TokenProvider(MemoryStore(), auth).login(lambda _: None)


def test_env_access_token_overrides_and_needs_no_config(tmp_path: Path) -> None:
    env = {"TEAMS_ACCESS_TOKEN": "pasted", "XDG_CONFIG_HOME": str(tmp_path)}
    source = build_token_provider(env)
    assert isinstance(source, StaticToken)
    assert source.access_token() == "pasted"


def test_without_env_token_builds_keyring_backed_provider(tmp_path: Path) -> None:
    built: list[AuthConfig] = []

    def fake_msal(config: AuthConfig) -> FakeAuthenticator:
        built.append(config)
        return FakeAuthenticator()

    env = {"TEAMS_CLIENT_ID": "cid", "XDG_CONFIG_HOME": str(tmp_path)}
    provider = build_token_provider(env, authenticator_factory=fake_msal)
    assert isinstance(provider, TokenProvider)
    assert built == [AuthConfig("cid", "organizations")]


# --- secret-tool adapter ------------------------------------------------------


def test_secret_tool_lookup_and_store_commands() -> None:
    calls: list[tuple[list[str], dict[str, Any]]] = []

    def run(args: list[str], **kwargs: Any) -> SimpleNamespace:
        calls.append((args, kwargs))
        return SimpleNamespace(returncode=0, stdout="rt-9\n", stderr="")

    store = SecretToolStore("cid", run=run)
    assert store.load() == "rt-9"
    store.save("rt-10")

    assert calls[0][0] == ["secret-tool", "lookup", "service", "teams-mcp", "account", "cid"]
    assert calls[1][0][:2] == ["secret-tool", "store"]
    assert calls[1][0][-4:] == ["service", "teams-mcp", "account", "cid"]
    assert calls[1][1]["input"] == "rt-10"  # secret goes through stdin, never argv
    assert "rt-10" not in calls[1][0]


def test_secret_tool_missing_entry_and_failures() -> None:
    missing = SecretToolStore("cid", run=lambda *_a, **_k: SimpleNamespace(returncode=1, stdout="", stderr=""))
    assert missing.load() is None

    failing = SecretToolStore("cid", run=lambda *_a, **_k: SimpleNamespace(returncode=1, stdout="", stderr="locked"))
    with pytest.raises(AuthError, match="locked"):
        failing.save("rt")

    def absent(*_a: Any, **_k: Any) -> Any:
        raise FileNotFoundError("secret-tool")

    with pytest.raises(AuthError, match="libsecret-tools"):
        SecretToolStore("cid", run=absent).load()


# --- MSAL adapter ---------------------------------------------------------------


def test_msal_adapter_delegates_to_injected_app() -> None:
    class FakeApp:
        def initiate_device_flow(self, scopes: list[str]) -> dict[str, Any]:
            return {"user_code": "X", "scopes": scopes}

        def acquire_token_by_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
            return {"access_token": "a", "flow": flow}

        def acquire_token_by_refresh_token(self, token: str, scopes: list[str]) -> dict[str, Any]:
            return {"access_token": token, "scopes": scopes}

    auth = MsalAuthenticator(AuthConfig("cid"), app=FakeApp())
    flow = auth.start_device_flow(SCOPES)
    assert flow == {"user_code": "X", "scopes": SCOPES}
    assert auth.finish_device_flow(flow)["flow"] is flow
    assert auth.refresh("rt", SCOPES) == {"access_token": "rt", "scopes": SCOPES}
