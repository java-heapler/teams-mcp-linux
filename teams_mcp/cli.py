"""Microsoft Teams CLI entry point."""

from __future__ import annotations

import json
from collections.abc import Callable
from typing import Any, Protocol, cast

import click
from rich.console import Console
from rich.table import Table

from teams_mcp import __version__
from teams_mcp.agent import build_schema
from teams_mcp.auth import AuthError, signin_provider
from teams_mcp.client import ChatLookupError, TeamsClient

console = Console()


class TeamsClientPort(Protocol):
    """Operations the CLI uses, injectable for isolated command checks."""

    def send_message(self, message: str, chat_id: str) -> dict[str, Any]: ...

    def resolve_chat(self, recipient: str) -> dict[str, str]: ...

    def read_recent_messages(self, limit: int = 10) -> list[dict[str, Any]]: ...


ClientFactory = Callable[[], TeamsClientPort]


@click.group(
    context_settings={"help_option_names": ["-h", "--help"]},
    no_args_is_help=True,
)
@click.version_option(
    __version__,
    "--version",
    "-V",
    prog_name="teams",
)
@click.pass_context
def cli(ctx: click.Context) -> None:
    """Microsoft Teams command line tools."""
    ctx.ensure_object(dict)
    ctx.obj.setdefault("client_factory", TeamsClient)
    ctx.obj.setdefault("auth_factory", signin_provider)


def _client(ctx: click.Context) -> TeamsClientPort:
    factory = cast(ClientFactory, ctx.obj["client_factory"])
    return factory()


@cli.command("send")
@click.argument("message", type=click.STRING)
@click.option(
    "--chat-id",
    "-c",
    type=click.STRING,
    default=None,
    help="Microsoft Graph chat ID.",
)
@click.option(
    "--recipient",
    "-r",
    type=click.STRING,
    default=None,
    help="Display name or email of the other person in a one-on-one chat; "
    "resolved through /me/chats. Fails on zero or several matches.",
)
@click.option(
    "--approve-send",
    is_flag=True,
    help="Really send. Without it, print what would be sent and send nothing.",
)
@click.option("-j", "--json", "as_json", is_flag=True, help="Output JSON.")
@click.pass_context
def send_cmd(
    ctx: click.Context,
    message: str,
    chat_id: str | None,
    recipient: str | None,
    approve_send: bool,
    as_json: bool,
) -> None:
    """Send a Teams chat message through Microsoft Graph (needs --approve-send)."""
    if bool(chat_id) == bool(recipient):
        raise click.UsageError("Give exactly one of --chat-id or --recipient.")
    client = _client(ctx)
    name = None
    if recipient:
        try:
            chat = client.resolve_chat(recipient)
        except (ChatLookupError, AuthError, OSError) as exc:
            raise click.ClickException(str(exc)) from exc
        chat_id, name = chat["id"], chat["name"]
    assert chat_id

    if not approve_send:
        preview = {
            "status": "not_sent",
            "reason": "--approve-send not given",
            "chat_id": chat_id,
            "recipient": name,
            "message": message,
        }
        if as_json:
            click.echo(json.dumps(preview, ensure_ascii=False))
        else:
            target = f"{name} ({chat_id})" if name else chat_id
            click.echo(f"NOT SENT (add --approve-send to send).\nTo: {target}\nMessage: {message}")
        return

    response = client.send_message(message=message, chat_id=chat_id)
    if as_json:
        click.echo(json.dumps(response, ensure_ascii=False))
    elif response.get("status") == "sent":
        console.print(f"[bold green]Message sent to Teams chat {chat_id}[/bold green]", markup=True)
    if response.get("status") != "sent":
        if not as_json:
            click.echo(f"Failed to send message: {response.get('error')}")
        ctx.exit(1)


@cli.group("auth", no_args_is_help=True)
def auth_group() -> None:
    """Microsoft Graph sign-in."""


@auth_group.command("login")
@click.pass_context
def auth_login(ctx: click.Context) -> None:
    """Sign in with a device code; stores the refresh token with secret-tool."""
    try:
        ctx.obj["auth_factory"]().login(click.echo)
    except AuthError as exc:
        raise click.ClickException(str(exc)) from exc
    click.echo("Signed in. Refresh token stored in the keyring (secret-tool).")


@cli.command("read")
@click.option(
    "--limit",
    "-l",
    type=click.IntRange(min=1, max=100),
    default=10,
    show_default=True,
    help="Maximum number of chats or messages to retrieve (1–100).",
)
@click.option("-j", "--json", "as_json", is_flag=True, help="Output JSON.")
@click.pass_context
def read_cmd(ctx: click.Context, limit: int, as_json: bool) -> None:
    """Read recent Teams messages or chats."""
    response = _client(ctx).read_recent_messages(limit=limit)
    if as_json:
        click.echo(json.dumps(response, ensure_ascii=False, indent=2))
        return

    table = Table(title="Microsoft Teams Recent Messages / Status")
    table.add_column("Property", style="cyan")
    table.add_column("Details", style="green")

    for item in response:
        if "error" in item:
            table.add_row("Error", str(item["error"]))
        elif "status" in item:
            table.add_row(str(item.get("status", "info")), str(item.get("message", "")))
        else:
            table.add_row(
                str(item.get("id", "Chat")),
                str(item.get("topic", item.get("chatType", "Direct"))),
            )

    console.print(table)


@cli.group("agent", no_args_is_help=True)
def agent_group() -> None:
    """Machine-readable command information for agent integrations."""


@agent_group.command("schema")
def agent_schema() -> None:
    """Print the complete CLI command schema as JSON."""
    click.echo(json.dumps(build_schema(cli), ensure_ascii=False, separators=(",", ":")))


def main() -> None:
    """Run the Teams CLI."""
    cli()


if __name__ == "__main__":
    main()
