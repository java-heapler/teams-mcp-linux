"""Live read-only check against Microsoft Graph. Skipped unless TEAMS_LIVE=1. Never sends."""

from __future__ import annotations

import os

import pytest

from teams_mcp.client import TeamsClient

pytestmark = pytest.mark.skipif(os.environ.get("TEAMS_LIVE") != "1", reason="set TEAMS_LIVE=1")


def test_live_read_returns_chats() -> None:
    chats = TeamsClient().read_recent_messages(1)
    assert chats and "error" not in chats[0] and "status" not in chats[0]
