"""Teams account intake: Graph change-notification → Hermes session → Graph reply.

Receives Graph change notifications for aiagent@kirin.co.kr DMs and channel @mentions
via the ``msgraph_webhook`` adapter's ``add_notification_scheduler`` extension hook.
For each notification:

1. Parse the notification resource to determine chat vs. channel context.
2. Fetch the full chatMessage via Graph delegated auth (the notification payload only
   carries the resource path + id; the body/sender/mentions live on the full entity).
3. Filter self/echo: skip messages where the sender is aiagent itself (the delegated
   account), so reply echoes do not create loops.
4. For channel messages, only act when Graph ``mentions`` identify aiagent; for DMs
   every message is actionable.
5. Build a ``MessageEvent`` with the real sender identity and route it into the
   adapter's ``handle_message`` so it enters the Hermes gateway session pipeline.
6. Provide a ``send_fn`` that the adapter's ``send()`` delegates to, posting replies
   as aiagent via Graph delegated auth to the exact chat/thread.

Auth: all Graph calls use the delegated token from ``~/.hermes/msgraph_integration.py``
(device-code flow, persistent cache). The application token does not carry
Chat.ReadWrite.All / ChannelMessage.Read.All, so subscriptions, fetch, and send must
all use the delegated flow.
"""

from __future__ import annotations

import logging
import re
from typing import Any, Awaitable, Callable, Dict, Optional

import httpx

from gateway.platforms.event import MessageEvent, MessageType
from gateway.platforms.base import SendResult

logger = logging.getLogger(__name__)

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
# Resource patterns that indicate a chatMessage notification (not a meeting/call artifact).
_CHAT_MSG_ODATA_TYPE = "microsoft.graph.chatmessage"
# Resource path patterns for chat vs. channel messages.
# Chat:   chats('{chat-id}')/messages('{msg-id}')  or /chats/{chat-id}/messages/{msg-id}
# Channel: teams('{team-id}')/channels('{channel-id}')/messages('{msg-id}')
_CHAT_RE = re.compile(r"chats\(['\"]([^'\"]+)['\"]\)/messages\(['\"]([^'\"]+)['\"]\)", re.IGNORECASE)
_CHAT_RE_SLASH = re.compile(r"/chats/([^/]+)/messages/([^/]+)", re.IGNORECASE)
_CHANNEL_RE = re.compile(
    r"teams\(['\"]([^'\"]+)['\"]\)/channels\(['\"]([^'\"]+)['\"]\)/messages\(['\"]([^'\"]+)['\"]\)",
    re.IGNORECASE)
_CHANNEL_RE_SLASH = re.compile(
    r"/teams/([^/]+)/channels/([^/]+)/messages/([^/]+)", re.IGNORECASE)

# HTML tag stripper for message body content (Teams messages often have contentType html).
_TAG_RE = re.compile(r"<[^>]+>")


def _strip_html(text: str) -> str:
    """Strip HTML tags from Teams message body content for plain-text display."""
    # Preserve content of <at> tags (mention names) by replacing with inner text.
    text = re.sub(r"<at[^>]*>(.*?)</at>", r"\1", text, flags=re.IGNORECASE | re.DOTALL)
    # Convert <br> and </p><p> to newlines.
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"</p>\s*<p[^>]*>", "\n", text, flags=re.IGNORECASE)
    text = _TAG_RE.sub("", text)
    # Decode common HTML entities.
    text = (text.replace("&nbsp;", " ").replace("&amp;", "&")
                .replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
                .replace("&#39;", "'"))
    return text.strip()


class TeamsAccountIntakeError(RuntimeError):
    """Base class for Teams account intake errors."""


class GraphClientProtocol:
    """Structural protocol for the async Graph client used by the intake pipeline.

    ``GraphDelegatedClient`` implements this in production; tests inject a fake.
    """

    async def get_json(self, path: str) -> dict[str, Any]:
        raise NotImplementedError

    async def post_json(self, path: str, body: dict[str, Any]) -> dict[str, Any]:
        raise NotImplementedError


class GraphDelegatedClient(GraphClientProtocol):
    """Thin async Graph client backed by the delegated token from msgraph_integration.

    Auth is imported lazily so the plugin can be loaded in environments where
    ``~/.hermes/msgraph_integration.py`` or ``msal`` is not installed (tests inject
    a fake client).
    """

    def __init__(self, *, auth_fn: Optional[Callable[[], str]] = None,
                 transport: Optional[httpx.AsyncBaseTransport] = None) -> None:
        self._auth_fn = auth_fn
        self._transport = transport

    def _get_token(self) -> str:
        if self._auth_fn is not None:
            return self._auth_fn()
        from msgraph_integration import delegated_auth  # type: ignore[import-not-found]
        result = delegated_auth()
        if not result.get("ok"):
            raise TeamsAccountIntakeError(
                f"Graph delegated auth failed: {result.get('error') or result.get('error_description')}")
        return result["_token"]

    async def get_json(self, path: str) -> dict[str, Any]:
        token = self._get_token()
        headers = {"Authorization": f"Bearer {token}"}
        async with httpx.AsyncClient(timeout=30.0, transport=self._transport) as client:
            resp = await client.get(f"{GRAPH_BASE}{path}", headers=headers)
        if resp.status_code != 200:
            raise TeamsAccountIntakeError(
                f"Graph GET {path} returned {resp.status_code}: {resp.text[:500]}")
        return resp.json()

    async def post_json(self, path: str, body: dict[str, Any]) -> dict[str, Any]:
        token = self._get_token()
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
        async with httpx.AsyncClient(timeout=30.0, transport=self._transport) as client:
            resp = await client.post(f"{GRAPH_BASE}{path}", headers=headers, json=body)
        if resp.status_code not in (200, 201):
            raise TeamsAccountIntakeError(
                f"Graph POST {path} returned {resp.status_code}: {resp.text[:500]}")
        return resp.json()


def parse_notification_resource(notification: dict[str, Any]) -> Optional[dict[str, str]]:
    """Parse a Graph change notification's resource path to determine message context.

    Returns a dict with keys describing the message location, or None if the
    notification is not a chatMessage we handle:

    - DM (1:1 or group chat):  {"type": "chat", "chat_id": ..., "message_id": ...}
    - Channel message:         {"type": "channel", "team_id": ..., "channel_id": ..., "message_id": ...}

    The notification ``resource`` field is the primary source; ``resourceData.@odata.id``
    is a fallback (Graph sends both with the same value).
    """
    resource = str(notification.get("resource") or "")
    resource_data = notification.get("resourceData")
    if not isinstance(resource_data, dict):
        resource_data = {}
    odata_id = str(resource_data.get("@odata.id") or "")
    odata_type = str(resource_data.get("@odata.type") or "").lower()

    # Only handle chatMessage notifications.
    if odata_type and _CHAT_MSG_ODATA_TYPE not in odata_type:
        return None

    # Try both the resource string and the @odata.id.
    for candidate in (resource, odata_id):
        if not candidate:
            continue
        # Chat: chats('id')/messages('id') or /chats/id/messages/id
        m = _CHAT_RE.search(candidate) or _CHAT_RE_SLASH.search(candidate)
        if m:
            return {"type": "chat", "chat_id": m.group(1), "message_id": m.group(2)}
        # Channel: teams('tid')/channels('cid')/messages('mid')
        m = _CHANNEL_RE.search(candidate) or _CHANNEL_RE_SLASH.search(candidate)
        if m:
            return {"type": "channel", "team_id": m.group(1),
                    "channel_id": m.group(2), "message_id": m.group(3)}

    # If odata_type confirms chatMessage but the resource doesn't match known patterns,
    # still return None — we can't route a message we can't locate.
    return None


def build_fetch_path(parsed: dict[str, str]) -> str:
    """Build the Graph v1.0 GET path to fetch the full chatMessage entity."""
    if parsed["type"] == "chat":
        return f"/chats/{parsed['chat_id']}/messages/{parsed['message_id']}"
    return (f"/teams/{parsed['team_id']}/channels/{parsed['channel_id']}"
            f"/messages/{parsed['message_id']}")


def extract_sender(message: dict[str, Any]) -> dict[str, Optional[str]]:
    """Extract sender identity from a chatMessage's ``from`` field."""
    from_field = message.get("from") or {}
    user = from_field.get("user") or {}
    app = from_field.get("application") or {}
    return {
        "user_id": str(user.get("id") or "") or None,
        "user_name": str(user.get("displayName") or "") or None,
        "app_id": str(app.get("id") or "") or None,
        "app_name": str(app.get("displayName") or "") or None,
    }


def extract_body_text(message: dict[str, Any]) -> str:
    """Extract plain-text body from a chatMessage's ``body`` field."""
    body = message.get("body") or {}
    content = str(body.get("content") or "")
    content_type = str(body.get("contentType") or "text").lower()
    if content_type == "html":
        return _strip_html(content)
    return content.strip()


def mentions_include_account(message: dict[str, Any], account_user_id: str,
                              account_upn: Optional[str] = None) -> bool:
    """Check whether the message's ``mentions`` array references the aiagent account.

    Graph mentions for user mentions carry ``mentioned.user.id``. For conversation
    (channel) mentions, ``mentioned.conversation.id`` matches the channel id. We check
    the user id against the account's Entra object id, and optionally the UPN.
    """
    if not account_user_id:
        return False
    mentions = message.get("mentions") or []
    for mention in mentions:
        if not isinstance(mention, dict):
            continue
        mentioned = mention.get("mentioned") or {}
        user = mentioned.get("user") or {}
        mention_user_id = str(user.get("id") or "")
        if mention_user_id and mention_user_id == account_user_id:
            return True
        # Some mention payloads carry displayName instead of id.
        mention_text = str(mention.get("mentionText") or "").lower()
        if account_upn and account_upn.lower() in mention_text:
            return True
    return False


def is_self_message(message: dict[str, Any], account_user_id: str,
                    account_upn: Optional[str] = None) -> bool:
    """Determine whether the message sender is aiagent itself (echo/loop prevention).

    A message is "self" when the sender's Entra user id matches the account's user id,
    or when the sender's application identity is the one we act as. This prevents
    the bot from processing its own outgoing replies.
    """
    sender = extract_sender(message)
    if account_user_id and sender["user_id"] == account_user_id:
        return True
    # If the message came from an application (bot), check by app id.
    # The delegated account posts as a user, not an app, so app sends are never
    # our own echoes — but we still check user id above as the primary path.
    if account_upn and sender["user_name"] and account_upn.lower() == sender["user_name"].lower():
        return True
    return False


def build_message_event(adapter: Any, parsed: dict[str, str], message: dict[str, Any],
                        sender: dict[str, Optional[str]], body_text: str) -> MessageEvent:
    """Build a ``MessageEvent`` from the fetched chatMessage for Hermes dispatch.

    Routes replies to the exact chat/thread: DMs use ``chat_id`` as the session key,
    channel messages use ``team_id/channel_id`` so replies land in the right channel.
    The parsed routing context is embedded in ``metadata["_teams_intake_parsed"]`` so
    the send_fn can route the outbound reply to the correct Graph endpoint.
    """
    chat_id = parsed.get("chat_id") or f"{parsed.get('team_id', '')}/{parsed.get('channel_id', '')}"
    chat_type = "dm" if parsed["type"] == "chat" else "channel"
    chat_name = (message.get("chatId") or chat_id) if chat_type == "dm" else parsed.get("channel_id", "")
    # For channel messages, thread_id = message_id so replies thread under the original.
    thread_id = parsed.get("message_id") if chat_type == "channel" else None

    source = adapter.build_source(
        chat_id=chat_id, chat_name=chat_name, chat_type=chat_type,
        user_id=sender["user_id"], user_name=sender["user_name"],
        thread_id=thread_id, message_id=parsed.get("message_id"))
    return MessageEvent(
        text=body_text, message_type=MessageType.TEXT, source=source,
        raw_message=message, message_id=parsed.get("message_id"),
        user_id=sender["user_id"], user_name=sender["user_name"],
        metadata={"_teams_intake_parsed": parsed})


async def send_graph_reply(client: GraphClientProtocol, chat_id: str, content: str,
                            parsed: Optional[dict[str, str]] = None,
                            reply_to: Optional[str] = None) -> SendResult:
    """Post a reply as aiagent to the Graph chat/channel identified by ``parsed``.

    For DMs: POST /chats/{chat_id}/messages
    For channel messages: POST /teams/{team_id}/channels/{channel_id}/messages
    If ``parsed`` is None, ``chat_id`` is expected to carry the routing info.
    """
    # Determine the target path from parsed context or chat_id encoding.
    if parsed is not None:
        if parsed["type"] == "chat":
            path = f"/chats/{parsed['chat_id']}/messages"
        else:
            parent_id = reply_to or parsed.get("message_id")
            base = f"/teams/{parsed['team_id']}/channels/{parsed['channel_id']}/messages"
            path = f"{base}/{parent_id}/replies" if parent_id else base
    else:
        # chat_id for DMs is the chat id; for channels it's "team_id/channel_id".
        if "/" in chat_id:
            team_id, channel_id = chat_id.split("/", 1)
            path = f"/teams/{team_id}/channels/{channel_id}/messages"
        else:
            path = f"/chats/{chat_id}/messages"

    body: dict[str, Any] = {
        "body": {"contentType": "text", "content": content},
    }
    try:
        result = await client.post_json(path, body)
        return SendResult(success=True, message_id=str(result.get("id") or ""),
                          raw_response=result)
    except Exception as exc:
        logger.warning("[teams_account_intake] Graph reply failed for %s: %s", chat_id, exc)
        return SendResult(success=False, error=str(exc), error_kind="unknown")


class TeamsAccountIntake:
    """Main intake processor: notification → fetch → filter → dispatch → reply.

    Designed for dependency injection: the Graph client, account identity, and adapter
    handle are all injectable so tests can exercise the full pipeline without real
    Graph credentials or network access.
    """

    def __init__(self, *, adapter: Any, graph_client: GraphClientProtocol,
                 account_user_id: str = "", account_upn: str = "aiagent@kirin.co.kr") -> None:
        self._adapter = adapter
        self._client = graph_client
        self._account_user_id = account_user_id
        self._account_upn = account_upn
        # Cache the account's Entra user id if not provided (resolve via /me).
        self._account_id_resolved = bool(account_user_id)
        self._routes: dict[str, dict[str, str]] = {}

    async def _ensure_account_user_id(self) -> str:
        """Resolve the delegated account's Entra user id via /me if not provided."""
        if self._account_id_resolved and self._account_user_id:
            return self._account_user_id
        try:
            me = await self._client.get_json("/me")
            self._account_user_id = str(me.get("id") or "")
            self._account_id_resolved = True
        except Exception as exc:
            logger.warning("[teams_account_intake] Could not resolve account user id: %s", exc)
        return self._account_user_id

    async def process_notification(self, notification: dict[str, Any], event: Any) -> bool:
        """Handle a chatMessage notification and return whether it was claimed."""
        parsed = parse_notification_resource(notification)
        if parsed is None:
            return False

        account_user_id = await self._ensure_account_user_id()
        fetch_path = build_fetch_path(parsed)
        try:
            message = await self._client.get_json(fetch_path)
        except Exception as exc:
            logger.warning("[teams_account_intake] Failed to fetch message %s: %s", fetch_path, exc)
            return True

        if is_self_message(message, account_user_id, self._account_upn):
            logger.debug("[teams_account_intake] Skipping self-message echo (sender=aiagent)")
            return True

        if parsed["type"] == "channel" and not mentions_include_account(
            message, account_user_id, self._account_upn
        ):
            logger.debug("[teams_account_intake] Skipping channel message without aiagent mention")
            return True

        sender = extract_sender(message)
        body_text = extract_body_text(message)
        if not body_text:
            logger.debug("[teams_account_intake] Skipping empty message body")
            return True

        msg_event = build_message_event(
            self._adapter, parsed, message, sender, body_text)
        self._routes[msg_event.source.chat_id] = parsed
        logger.info("[teams_account_intake] Dispatching %s message from %s to Hermes session",
                    parsed["type"], sender["user_name"] or sender["user_id"] or "unknown")
        await self._adapter.handle_message(msg_event)
        return True

    def make_send_fn(self) -> Callable[..., Awaitable[SendResult]]:
        """Build the ``send_fn`` for the adapter's ``set_send_fn`` injection.

        The returned callable matches the adapter's ``send()`` signature and routes
        replies to the correct Graph endpoint using the source metadata stored in
        the MessageEvent that ``process_notification`` dispatched.
        """
        async def _send(*, chat_id: str, content: str,
                        reply_to: Optional[str] = None,
                        metadata: Optional[Dict[str, Any]] = None) -> SendResult:
            parsed = self._routes.get(chat_id)
            if metadata and isinstance(metadata.get("_teams_intake_parsed"), dict):
                parsed = metadata["_teams_intake_parsed"]
            return await send_graph_reply(
                self._client, chat_id, content, parsed=parsed, reply_to=reply_to)
        return _send
