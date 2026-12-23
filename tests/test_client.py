"""Offline tests for the Graph client. HTTP goes through a fake port."""

from __future__ import annotations

import json
from typing import Any

import pytest

from teams_mcp.auth import AuthError, StaticToken
from teams_mcp.client import GRAPH, ChatLookupError, TeamsClient, UrllibHttp


class FakeHttp:
    def __init__(self, pages: dict[str, dict[str, Any]] | None = None) -> None:
        self.pages = pages or {}
        self.calls: list[tuple[str, str, dict[str, str], bytes | None]] = []

    def request(
        self, method: str, url: str, headers: dict[str, str], body: bytes | None = None
    ) -> dict[str, Any]:
        self.calls.append((method, url, headers, body))
        return self.pages.get(url, {"id": "msg-1"})


def _chat(chat_id: str, *members: tuple[str, str | None], kind: str = "oneOnOne") -> dict[str, Any]:
    return {
        "id": chat_id,
        "chatType": kind,
        "members": [{"displayName": name, "email": email} for name, email in members],
    }


ME = ("Me Myself", "me@example.com")
FIRST = f"{GRAPH}/me/chats?$expand=members&$top=50"


def test_read_uses_token_and_returns_chats() -> None:
    http = FakeHttp({f"{GRAPH}/me/chats?$top=3": {"value": [{"id": "chat-1"}]}})
    assert TeamsClient("token", http=http).read_recent_messages(3) == [{"id": "chat-1"}]
    assert http.calls[0][2]["Authorization"] == "Bearer token"


def test_read_reports_errors_and_missing_sign_in() -> None:
    class Broken(FakeHttp):
        def request(self, *_: Any, **__: Any) -> dict[str, Any]:
            raise OSError("offline")

    assert TeamsClient("token", http=Broken()).read_recent_messages() == [{"error": "offline"}]

    class NoLogin:
        def access_token(self) -> str:
            raise AuthError("Not signed in: run `teams auth login`")

    info = TeamsClient(tokens=NoLogin(), http=FakeHttp()).read_recent_messages()
    assert info[0]["status"] == "info"
    assert "teams auth login" in info[0]["message"]


def test_send_posts_to_graph_chat() -> None:
    http = FakeHttp()
    result = TeamsClient(tokens=StaticToken("t"), http=http).send_message("hello", chat_id="19:abc")
    assert result == {"status": "sent", "channel": "graph_api", "response": {"id": "msg-1"}}
    method, url, _, body = http.calls[0]
    assert (method, url) == ("POST", f"{GRAPH}/chats/19:abc/messages")
    assert json.loads(body or b"") == {"body": {"content": "hello"}}


def test_send_errors_are_returned() -> None:
    class Broken(FakeHttp):
        def request(self, *_: Any, **__: Any) -> dict[str, Any]:
            raise OSError("403")

    assert TeamsClient("t", http=Broken()).send_message("hi", chat_id="c") == {
        "status": "error",
        "error": "403",
    }


def test_resolve_by_display_name_or_email_across_pages() -> None:
    second = f"{GRAPH}/me/chats?page=2"
    http = FakeHttp(
        {
            FIRST: {
                "value": [
                    _chat("group", ME, ("Ana Diaz", "ana@example.com"), kind="group"),
                    _chat("c-bob", ME, ("Bob Lee", "bob@example.com")),
                ],
                "@odata.nextLink": second,
            },
            second: {"value": [_chat("c-ana", ME, ("Ana Diaz", "ana@example.com"))]},
        }
    )
    client = TeamsClient("t", http=http)
    assert client.resolve_chat("ana diaz") == {"id": "c-ana", "name": "Ana Diaz"}
    assert client.resolve_chat("BOB@example.com") == {"id": "c-bob", "name": "Bob Lee"}


def test_resolve_zero_or_several_matches_never_guesses() -> None:
    http = FakeHttp(
        {
            FIRST: {
                "value": [
                    _chat("c-1", ME, ("Sam Park", "sam1@example.com")),
                    _chat("c-2", ME, ("Sam Park", "sam2@example.com")),
                    _chat("c-3", ME, ("No Mail", None)),
                ]
            }
        }
    )
    client = TeamsClient("t", http=http)
    with pytest.raises(ChatLookupError, match="No one-on-one chat"):
        client.resolve_chat("Nobody")
    with pytest.raises(ChatLookupError, match="2 one-on-one chats"):
        client.resolve_chat("Sam Park")
    with pytest.raises(ChatLookupError, match="empty"):
        client.resolve_chat("  ")


def test_urllib_adapter_builds_request(monkeypatch: Any) -> None:
    seen: list[Any] = []

    class Response:
        def __enter__(self) -> Response:
            return self

        def __exit__(self, *_: Any) -> None:
            return None

        def read(self) -> bytes:
            return b'{"ok": true}'

    monkeypatch.setattr(
        "teams_mcp.client.urllib.request.urlopen",
        lambda req, timeout: (seen.append((req, timeout)), Response())[1],
    )
    result = UrllibHttp().request("POST", "https://graph.invalid/x", {"A": "b"}, b"{}")
    assert result == {"ok": True}
    assert seen[0][0].get_method() == "POST"
    assert seen[0][0].data == b"{}"
