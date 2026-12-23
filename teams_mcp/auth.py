"""Microsoft Graph sign-in: device code login, refresh token in the keyring, silent refresh."""

from __future__ import annotations

import json
import os
import subprocess
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Protocol

SCOPES = ["Chat.ReadWrite", "User.Read"]  # MSAL adds offline_access itself
SERVICE = "teams-mcp"


class AuthError(RuntimeError):
    """Sign-in is missing, misconfigured or was refused."""


@dataclass(frozen=True)
class AuthConfig:
    client_id: str
    tenant: str = "organizations"

    @classmethod
    def load(cls, env: Mapping[str, str] = os.environ) -> AuthConfig:
        """Env TEAMS_CLIENT_ID / TEAMS_TENANT_ID, else $XDG_CONFIG_HOME/teams-mcp/config.json."""
        base = Path(env.get("XDG_CONFIG_HOME") or Path.home() / ".config")
        path = base / "teams-mcp" / "config.json"
        file = json.loads(path.read_text()) if path.is_file() else {}
        client_id = env.get("TEAMS_CLIENT_ID") or file.get("client_id")
        if not client_id:
            raise AuthError(f"No app client id: set TEAMS_CLIENT_ID or client_id in {path}.")
        tenant = env.get("TEAMS_TENANT_ID") or file.get("tenant") or "organizations"
        return cls(client_id, tenant)


class TokenStore(Protocol):
    def load(self) -> str | None: ...

    def save(self, secret: str) -> None: ...


class Authenticator(Protocol):
    def start_device_flow(self, scopes: list[str]) -> dict[str, Any]: ...

    def finish_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]: ...

    def refresh(self, refresh_token: str, scopes: list[str]) -> dict[str, Any]: ...


class TokenSource(Protocol):
    def access_token(self) -> str: ...


class SecretToolStore:
    """Refresh token in libsecret via `secret-tool`, keyed by app client id."""

    def __init__(self, account: str, run: Callable[..., Any] = subprocess.run) -> None:
        self._account = account
        self._run = run

    def _call(self, args: list[str], **kwargs: Any) -> Any:
        try:
            return self._run(
                ["secret-tool", *args, "service", SERVICE, "account", self._account],
                capture_output=True,
                text=True,
                **kwargs,
            )
        except FileNotFoundError as exc:
            raise AuthError("secret-tool not found: sudo apt install libsecret-tools") from exc

    def load(self) -> str | None:
        proc = self._call(["lookup"])
        return (proc.stdout.strip() or None) if proc.returncode == 0 else None

    def save(self, secret: str) -> None:
        proc = self._call(["store", "--label=teams-mcp refresh token"], input=secret)
        if proc.returncode != 0:
            raise AuthError(f"secret-tool store failed: {proc.stderr.strip()}")


class MsalAuthenticator:
    """Adapter over msal.PublicClientApplication."""

    def __init__(self, config: AuthConfig, app: Any = None) -> None:
        if app is None:  # pragma: no cover - real MSAL, exercised only live
            import msal

            app = msal.PublicClientApplication(
                config.client_id,
                authority=f"https://login.microsoftonline.com/{config.tenant}",
            )
        self._app = app

    def start_device_flow(self, scopes: list[str]) -> dict[str, Any]:
        return self._app.initiate_device_flow(scopes=scopes)

    def finish_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
        return self._app.acquire_token_by_device_flow(flow)

    def refresh(self, refresh_token: str, scopes: list[str]) -> dict[str, Any]:
        return self._app.acquire_token_by_refresh_token(refresh_token, scopes=scopes)


@dataclass(frozen=True)
class StaticToken:
    token: str

    def access_token(self) -> str:
        return self.token


class TokenProvider:
    """Gets access tokens silently from the stored refresh token."""

    def __init__(self, store: TokenStore, authenticator: Authenticator) -> None:
        self._store = store
        self._auth = authenticator
        self._access: str | None = None

    def access_token(self) -> str:
        if self._access is None:
            refresh_token = self._store.load()
            if not refresh_token:
                raise AuthError("Not signed in: run `teams auth login` (or set TEAMS_ACCESS_TOKEN).")
            self._access = self._take(self._auth.refresh(refresh_token, SCOPES))
        return self._access

    def login(self, echo: Callable[[str], None]) -> str:
        flow = self._auth.start_device_flow(SCOPES)
        if "user_code" not in flow:
            raise AuthError(_why(flow, "device code sign-in could not start"))
        echo(flow["message"])
        result = self._auth.finish_device_flow(flow)
        if "access_token" in result and not result.get("refresh_token"):
            raise AuthError("Sign-in returned no refresh token; nothing was stored.")
        self._access = self._take(result)
        return self._access

    def _take(self, result: dict[str, Any]) -> str:
        if "access_token" not in result:
            raise AuthError(_why(result, "token request failed"))
        if result.get("refresh_token"):
            self._store.save(result["refresh_token"])
        return result["access_token"]


def _why(result: dict[str, Any], fallback: str) -> str:
    return str(result.get("error_description") or result.get("error") or fallback)


def signin_provider(
    env: Mapping[str, str] = os.environ,
    authenticator_factory: Callable[[AuthConfig], Authenticator] = MsalAuthenticator,
) -> TokenProvider:
    config = AuthConfig.load(env)
    return TokenProvider(SecretToolStore(config.client_id), authenticator_factory(config))


def build_token_provider(
    env: Mapping[str, str] = os.environ,
    authenticator_factory: Callable[[AuthConfig], Authenticator] = MsalAuthenticator,
) -> TokenSource:
    """TEAMS_ACCESS_TOKEN overrides; otherwise refresh silently from the keyring."""
    if env.get("TEAMS_ACCESS_TOKEN"):
        return StaticToken(env["TEAMS_ACCESS_TOKEN"])
    return signin_provider(env, authenticator_factory)
