# teams-mcp

Installable Microsoft Teams CLI package. The `teams` command provides help,
version information, recent chat reads, and message sending through the
configured Teams client.

## Install and build

```bash
uv tool install -e .
teams --help
teams --version
```

For a local checkout, install the package with `uv tool install .`.

Build a wheel and source archive with:

```bash
uv build
```

## Commands

```bash
teams auth login
teams read --limit 5
teams read --limit 5 --json
teams send "text" --recipient "Ana Diaz"                 # preview only, sends nothing
teams send "text" --recipient "Ana Diaz" --approve-send  # really sends
teams agent schema
```

`teams agent schema` prints the command, option, and version contract as JSON.
This package currently exposes a CLI; it does not run an MCP server. Everything
goes through Microsoft Graph; there is no desktop automation.

## Sign-in

Register a public-client app in Entra ID with delegated `Chat.ReadWrite` and
`User.Read` and "Allow public client flows" on. Give the CLI its client id and
tenant through `TEAMS_CLIENT_ID` and `TEAMS_TENANT_ID` (default `organizations`),
or `client_id` and `tenant` in `$XDG_CONFIG_HOME/teams-mcp/config.json`.

`teams auth login` runs the MSAL device-code flow and stores the refresh token
with `secret-tool` (service `teams-mcp`, account = client id). After that, each
command gets an access token silently. A set `TEAMS_ACCESS_TOKEN` overrides all
of this.

## Sending

`send` needs exactly one of `--chat-id` or `--recipient`. `--recipient` matches
the other person's display name or email in your one-on-one chats
(`/me/chats`) and fails on zero or several matches; it never guesses. Without
`--approve-send`, `send` prints the target and message and sends nothing.

## Development

```bash
uv sync --locked --extra dev
uv run pytest -q
```

The pytest configuration measures `teams_mcp` and fails below 80% aggregate line
coverage. Tests use fakes for HTTP, MSAL and the keyring. They must not read credentials,
contact Microsoft, or send messages. `TEAMS_LIVE=1 uv run pytest` adds one
read-only live check (it never sends).
