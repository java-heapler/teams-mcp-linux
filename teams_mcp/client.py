"""Microsoft Teams client over Microsoft Graph."""

from __future__ import annotations

import json
import urllib.request
from typing import Any, Protocol

from teams_mcp.auth import AuthError, StaticToken, TokenSource, build_token_provider

GRAPH = "https://graph.microsoft.com/v1.0"


class ChatLookupError(LookupError):
    """--recipient matched no chat or more than one."""


class HttpPort(Protocol):
    def request(
        self, method: str, url: str, headers: dict[str, str], body: bytes | None = None
    ) -> dict[str, Any]: ...


class UrllibHttp:
    def request(
        self, method: str, url: str, headers: dict[str, str], body: bytes | None = None
    ) -> dict[str, Any]:
        req = urllib.request.Request(url, data=body, headers=headers, method=method)
        with urllib.request.urlopen(req, timeout=30) as resp:
            return json.loads(resp.read().decode() or "{}")


class TeamsClient:
    """Read chats, find a one-on-one chat, and send through Graph."""

    def __init__(
        self,
        token: str | None = None,
        http: HttpPort | None = None,
        tokens: TokenSource | None = None,
    ) -> None:
        self._tokens = tokens or (StaticToken(token) if token else None)
        self._http = http or UrllibHttp()

    def _call(self, method: str, url: str, body: dict[str, Any] | None = None) -> dict[str, Any]:
        if self._tokens is None:
            self._tokens = build_token_provider()
        headers = {
            "Authorization": f"Bearer {self._tokens.access_token()}",
            "Content-Type": "application/json",
        }
        data = json.dumps(body).encode() if body is not None else None
        return self._http.request(method, url, headers, data)

    def read_recent_messages(self, limit: int = 10) -> list[dict[str, Any]]:
        try:
            return self._call("GET", f"{GRAPH}/me/chats?$top={limit}").get("value", [])
        except AuthError as exc:
            return [{"status": "info", "message": str(exc)}]
        except Exception as exc:
            return [{"error": str(exc)}]

    def resolve_chat(self, recipient: str) -> dict[str, str]:
        """One-on-one chat whose other member's display name or email matches exactly."""
        wanted = recipient.strip().casefold()
        if not wanted:
            raise ChatLookupError("Recipient is empty.")
        matches: list[dict[str, str]] = []
        url: str | None = f"{GRAPH}/me/chats?$expand=members&$top=50"
        while url:
            page = self._call("GET", url)
            for chat in page.get("value", []):
                if chat.get("chatType") != "oneOnOne":
                    continue
                for member in chat.get("members") or []:
                    keys = {(member.get("displayName") or "").casefold(), (member.get("email") or "").casefold()}
                    if wanted in keys:
                        matches.append({"id": chat["id"], "name": member.get("displayName") or member.get("email")})
                        break
            url = page.get("@odata.nextLink")
        if not matches:
            raise ChatLookupError(f"No one-on-one chat with {recipient!r}.")
        if len(matches) > 1:
            ids = ", ".join(m["id"] for m in matches)
            raise ChatLookupError(
                f"{len(matches)} one-on-one chats match {recipient!r} ({ids}); pass --chat-id."
            )
        return matches[0]

    def send_message(self, message: str, chat_id: str) -> dict[str, Any]:
        try:
            response = self._call("POST", f"{GRAPH}/chats/{chat_id}/messages", {"body": {"content": message}})
        except Exception as exc:
            return {"status": "error", "error": str(exc)}
        return {"status": "sent", "channel": "graph_api", "response": response}
