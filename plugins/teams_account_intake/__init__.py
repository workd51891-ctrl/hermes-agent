"""Teams account intake plugin: Graph change-notification → Hermes session → Graph reply.

Registers a notification scheduler on the ``msgraph_webhook`` adapter that:
- Receives Graph change notifications for aiagent@kirin.co.kr DMs and channel @mentions
- Fetches the full chatMessage via Graph delegated auth
- Filters self/echo and non-mention channel messages
- Feeds actionable messages into the Hermes gateway session pipeline
- Provides a ``send_fn`` for replies as aiagent via Graph

The Bot Framework Teams adapter on port 3978 remains unchanged — this runs in parallel
via the msgraph_webhook adapter's Graph change-notification ingress.
"""

from __future__ import annotations

import logging
from typing import Any

from plugins.teams_account_intake.intake import (
    GraphDelegatedClient, TeamsAccountIntake, TeamsAccountIntakeError)

logger = logging.getLogger(__name__)

# Configurable account UPN (override via config.yaml plugins.teams_account_intake.account_upn).
_DEFAULT_ACCOUNT_UPN = "aiagent@kirin.co.kr"


def register(ctx) -> None:
    """Register the Teams account intake plugin on the msgraph_webhook adapter.

    Called by the plugin manager during gateway startup. The adapter must already
    be connected (the scheduler fan-out is wired at ``connect()`` time; we register
    via ``add_notification_scheduler`` which appends to the fan-out list).
    """
    # Read config for account UPN override.
    account_upn = _DEFAULT_ACCOUNT_UPN
    try:
        config = ctx.config or {}
        plugin_config = config.get("plugins", {}).get("teams_account_intake", {})
        account_upn = str(plugin_config.get("account_upn") or account_upn).strip() or account_upn
    except Exception:
        pass

    graph_client = GraphDelegatedClient()

    def _bind(_native: Any, adapter: Any) -> None:
        intake = TeamsAccountIntake(
            adapter=adapter, graph_client=graph_client, account_upn=account_upn)

        async def _scheduler(notification: dict[str, Any], event: Any) -> bool:
            return await intake.process_notification(notification, event)

        adapter.add_notification_scheduler(_scheduler)
        adapter.set_send_fn(intake.make_send_fn())
        logger.info("[teams_account_intake] Registered on msgraph_webhook adapter")

    # Platform handlers are the supported adapter-lifecycle extension point and
    # run during connect(), before the webhook router starts accepting traffic.
    ctx.register_platform_handler("msgraph_webhook", _bind)
