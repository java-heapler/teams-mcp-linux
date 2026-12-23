"""Offline contract tests for the Teams command line interface."""

from __future__ import annotations

import json
from collections.abc import Callable
from typing import Any

from click.testing import CliRunner

from teams_mcp.cli import cli
from teams_mcp.client import ChatLookupError


class FakeTeamsClient:
    def __init__(self) -> None:
        self.read_limits: list[int] = []
        self.send_calls: list[dict[str, Any]] = []

    def read_recent_messages(self, limit: int = 10) -> list[dict[str, str]]:
        self.read_limits.append(limit)
        return [{"id": "chat-1", "topic": "Example chat"}]

    def send_message(self, **kwargs: Any) -> dict[str, str]:
        self.send_calls.append(kwargs)
        return {"status": "sent"}

    def resolve_chat(self, recipient: str) -> dict[str, str]:
        if recipient == "Ana Diaz":
            return {"id": "c-ana", "name": "Ana Diaz"}
        raise ChatLookupError(f"No one-on-one chat with {recipient!r}.")


def _factory_for(client: FakeTeamsClient) -> Callable[[], FakeTeamsClient]:
    return lambda: client


def test_root_help_aliases_list_commands_without_creating_a_client() -> None:
    client = FakeTeamsClient()
    runner = CliRunner()

    for option in ("-h", "--help"):
        result = runner.invoke(cli, [option], obj={"client_factory": _factory_for(client)})

        assert result.exit_code == 0
        assert "read" in result.output
        assert "send" in result.output

    assert client.read_limits == []
    assert client.send_calls == []


def test_root_without_command_prints_help() -> None:
    client = FakeTeamsClient()
    result = CliRunner().invoke(cli, [], obj={"client_factory": _factory_for(client)})

    assert "read" in result.output
    assert "send" in result.output
    assert client.read_limits == []
    assert client.send_calls == []


def test_nested_command_help_is_read_only() -> None:
    client = FakeTeamsClient()
    runner = CliRunner()

    for command in (["read"], ["send"], ["agent"], ["agent", "schema"]):
        result = runner.invoke(
            cli, [*command, "-h"], obj={"client_factory": _factory_for(client)}
        )
        assert result.exit_code == 0

    assert client.read_limits == []
    assert client.send_calls == []


def test_version_option_is_read_only() -> None:
    client = FakeTeamsClient()
    runner = CliRunner()

    for option in ("-V", "--version"):
        result = runner.invoke(cli, [option], obj={"client_factory": _factory_for(client)})
        assert result.exit_code == 0
        assert "teams" in result.output.lower()

    assert client.read_limits == []
    assert client.send_calls == []


def test_read_json_uses_injected_client_and_never_sends(monkeypatch: Any) -> None:
    monkeypatch.delenv("TEAMS_ACCESS_TOKEN", raising=False)
    client = FakeTeamsClient()

    result = CliRunner().invoke(
        cli,
        ["read", "--limit", "4", "-j"],
        obj={"client_factory": _factory_for(client)},
    )

    assert result.exit_code == 0
    assert json.loads(result.output) == [{"id": "chat-1", "topic": "Example chat"}]
    assert client.read_limits == [4]
    assert client.send_calls == []


def test_read_table_formats_chat_status_and_error_rows() -> None:
    class RowsClient(FakeTeamsClient):
        def read_recent_messages(self, limit: int = 10) -> list[dict[str, str]]:
            return [
                {"id": "chat-1", "topic": "Topic"},
                {"chatType": "group"},
                {"status": "info", "message": "hint"},
                {"error": "offline"},
            ]

    result = CliRunner().invoke(
        cli,
        ["read"],
        obj={"client_factory": _factory_for(RowsClient())},
    )
    assert result.exit_code == 0
    assert "chat-1" in result.output
    assert "group" in result.output
    assert "offline" in result.output


def test_send_without_approval_prints_preview_and_sends_nothing() -> None:
    client = FakeTeamsClient()
    result = CliRunner().invoke(
        cli,
        ["send", "hello", "--chat-id", "19:abc", "-j"],
        obj={"client_factory": _factory_for(client)},
    )
    assert result.exit_code == 0
    preview = json.loads(result.output)
    assert preview["status"] == "not_sent"
    assert preview["chat_id"] == "19:abc"
    assert preview["message"] == "hello"
    assert client.send_calls == []

    text = CliRunner().invoke(
        cli,
        ["send", "[b]hi[/b]", "-r", "Ana Diaz"],
        obj={"client_factory": _factory_for(client)},
    )
    assert text.exit_code == 0
    assert "NOT SENT" in text.output
    assert "[b]hi[/b]" in text.output
    assert "c-ana" in text.output
    assert client.send_calls == []


def test_send_with_approval_sends_to_resolved_chat() -> None:
    client = FakeTeamsClient()
    result = CliRunner().invoke(
        cli,
        ["send", "hello", "--recipient", "Ana Diaz", "--approve-send", "-j"],
        obj={"client_factory": _factory_for(client)},
    )
    assert result.exit_code == 0
    assert json.loads(result.output) == {"status": "sent"}
    assert client.send_calls == [{"message": "hello", "chat_id": "c-ana"}]


def test_send_needs_exactly_one_target_and_fails_on_lookup_errors() -> None:
    client = FakeTeamsClient()
    runner = CliRunner()
    obj = {"client_factory": _factory_for(client)}

    for args in (["send", "hi", "--approve-send"], ["send", "hi", "-c", "x", "-r", "Ana Diaz"]):
        result = runner.invoke(cli, args, obj=obj)
        assert result.exit_code == 2
        assert "exactly one" in result.output

    missing = runner.invoke(cli, ["send", "hi", "-r", "Nobody", "--approve-send"], obj=obj)
    assert missing.exit_code == 1
    assert "No one-on-one chat" in missing.output
    assert client.send_calls == []


def test_send_failure_output() -> None:
    class FailedClient(FakeTeamsClient):
        def send_message(self, **kwargs: Any) -> dict[str, str]:
            return {"status": "error", "error": "offline"}

    failure = CliRunner().invoke(
        cli,
        ["send", "hello", "-c", "x", "--approve-send"],
        obj={"client_factory": _factory_for(FailedClient())},
    )
    assert failure.exit_code == 1
    assert "offline" in failure.output

    ok = CliRunner().invoke(
        cli,
        ["send", "hello", "-c", "x", "--approve-send"],
        obj={"client_factory": _factory_for(FakeTeamsClient())},
    )
    assert ok.exit_code == 0
    assert "sent" in ok.output.lower()


def test_auth_login_uses_injected_provider() -> None:
    class FakeProvider:
        def login(self, echo: Callable[[str], None]) -> str:
            echo("enter code ABC")
            return "secret-access-token"

    result = CliRunner().invoke(cli, ["auth", "login"], obj={"auth_factory": FakeProvider})
    assert result.exit_code == 0
    assert "enter code ABC" in result.output
    assert "Signed in" in result.output
    assert "secret-access-token" not in result.output


def test_auth_login_reports_errors() -> None:
    from teams_mcp.auth import AuthError

    def broken() -> Any:
        raise AuthError("set TEAMS_CLIENT_ID")

    result = CliRunner().invoke(cli, ["auth", "login"], obj={"auth_factory": broken})
    assert result.exit_code == 1
    assert "TEAMS_CLIENT_ID" in result.output


def test_main_calls_click_group(monkeypatch: Any) -> None:
    from teams_mcp import cli as cli_module

    called: list[bool] = []
    monkeypatch.setattr(cli_module, "cli", lambda: called.append(True))
    cli_module.main()
    assert called == [True]


def test_invalid_read_limit_is_rejected_before_client_creation() -> None:
    client = FakeTeamsClient()

    result = CliRunner().invoke(
        cli,
        ["read", "--limit", "0"],
        obj={"client_factory": _factory_for(client)},
    )

    assert result.exit_code != 0
    assert client.read_limits == []
    assert client.send_calls == []


def test_agent_schema_is_json_and_describes_cli_contract() -> None:
    result = CliRunner().invoke(cli, ["agent", "schema"])

    assert result.exit_code == 0
    schema = json.loads(result.output)
    assert schema["tool"] == "teams"
    assert {command["name"] for command in schema["commands"]} == {
        "send",
        "read",
        "auth login",
        "agent schema",
    }
    send = next(command for command in schema["commands"] if command["name"] == "send")
    params = {param["name"]: param for param in send["params"]}
    assert params["message"]["required"] is True
    assert "--chat-id" in params["chat_id"]["flags"]
    assert "--approve-send" in params["approve_send"]["flags"]
    assert {param["name"] for param in schema["global_params"]} == {"version"}
