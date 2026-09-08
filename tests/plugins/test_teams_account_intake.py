"""Behavior tests for the Teams account intake plugin.

Tests the full pipeline: Graph change-notification → message fetch → filter → Hermes
dispatch → Graph reply. Uses a fake Graph client and fake adapter so no real
credentials or network access are needed.
"""

from __future__ import annotations

import asyncio
import json
from typing import Any, Optional
from unittest.mock import MagicMock

import pytest

from gateway.config import Platform, PlatformConfig
from gateway.platforms.event import MessageEvent, MessageType
from gateway.platforms.msgraph_webhook import MSGraphWebhookAdapter
from gateway.platforms.base import SendResult
from plugins.teams_account_intake.intake import (
    GraphClientProtocol,
    GraphDelegatedClient,
    TeamsAccountIntake,
    TeamsAccountIntakeError,
    build_fetch_path,
    build_message_event,
    extract_body_text,
    extract_sender,
    is_self_message,
    mentions_include_account,
    parse_notification_resource,
    send_graph_reply,
    _strip_html,
)


# ---- Test helpers ----

class FakeGraphClient:
    """Fake Graph client that returns canned responses by path."""

    def __init__(self, responses: dict[str, dict[str, Any] | Exception] | None = None) -> None:
        self._responses = responses or {}
        self.post_calls: list[tuple[str, dict[str, Any]]] = []
        self.get_calls: list[str] = []

    async def get_json(self, path: str) -> dict[str, Any]:
        self.get_calls.append(path)
        if path not in self._responses:
            raise TeamsAccountIntakeError(f"Unexpected GET {path}")
        resp = self._responses[path]
        if isinstance(resp, Exception):
            raise resp
        return resp

    async def post_json(self, path: str, body: dict[str, Any]) -> dict[str, Any]:
        self.post_calls.append((path, body))
        if path not in self._responses:
            return {"id": "reply-msg-1", "body": body.get("body", {})}
        resp = self._responses[path]
        if isinstance(resp, Exception):
            raise resp
        return resp


class FakeAdapter:
    """Minimal adapter mock for intake tests."""

    def __init__(self) -> None:
        self.dispatched: list[MessageEvent] = []
        self.send_fn_set = False
        self._send_fn = None

    def build_source(self, **kwargs: Any) -> Any:
        # Return kwargs as a SimpleNamespace-like object.
        from types import SimpleNamespace
        return SimpleNamespace(**kwargs, platform=Platform.MSGRAPH_WEBHOOK)

    async def handle_message(self, event: MessageEvent) -> None:
        self.dispatched.append(event)

    def set_send_fn(self, fn: Any) -> None:
        self._send_fn = fn
        self.send_fn_set = True

    async def send(self, chat_id: str, content: str, **kw: Any) -> SendResult:
        if self._send_fn:
            return await self._send_fn(chat_id=chat_id, content=content, **kw)
        return SendResult(success=True)


def _dm_notification(chat_id: str = "19:test-chat@thread.v2",
                     message_id: str = "1700000000001") -> dict[str, Any]:
    return {
        "id": f"notif-dm-{message_id}",
        "subscriptionId": "sub-dm-1",
        "changeType": "created",
        "resource": f"chats('{chat_id}')/messages('{message_id}')",
        "resourceData": {
            "id": message_id,
            "@odata.type": "#Microsoft.Graph.chatMessage",
            "@odata.id": f"chats('{chat_id}')/messages('{message_id}')",
        },
        "clientState": "expected-client-state",
    }


def _channel_notification(team_id: str = "team-abc-123",
                          channel_id: str = "19:channel@thread.tacv2",
                          message_id: str = "1700000000002") -> dict[str, Any]:
    return {
        "id": f"notif-ch-{message_id}",
        "subscriptionId": "sub-ch-1",
        "changeType": "created",
        "resource": (f"teams('{team_id}')/channels('{channel_id}')"
                     f"/messages('{message_id}')"),
        "resourceData": {
            "id": message_id,
            "@odata.type": "#Microsoft.Graph.chatMessage",
            "@odata.id": (f"teams('{team_id}')/channels('{channel_id}')"
                          f"/messages('{message_id}')"),
        },
        "clientState": "expected-client-state",
    }


def _chat_message(message_id: str, chat_id: str, sender_id: str = "user-001",
                   sender_name: str = "Alice", body: str = "Hello aiagent!",
                   content_type: str = "text", mentions: list | None = None) -> dict[str, Any]:
    return {
        "id": message_id,
        "chatId": chat_id,
        "from": {
            "user": {
                "id": sender_id,
                "displayName": sender_name,
                "userIdentityType": "aadUser",
            },
        },
        "body": {"contentType": content_type, "content": body},
        "mentions": mentions or [],
    }


def _channel_message(message_id: str, sender_id: str = "user-001",
                       sender_name: str = "Bob", body: str = "Hi",
                       content_type: str = "text",
                       mentions: list | None = None) -> dict[str, Any]:
    return {
        "id": message_id,
        "from": {
            "user": {
                "id": sender_id,
                "displayName": sender_name,
                "userIdentityType": "aadUser",
            },
        },
        "body": {"contentType": content_type, "content": body},
        "mentions": mentions or [],
    }


# ---- parse_notification_resource ----

class TestParseNotificationResource:

    def test_dm_notification_parsed_as_chat(self):
        notif = _dm_notification("19:abc@thread.v2", "msg-001")
        parsed = parse_notification_resource(notif)
        assert parsed is not None
        assert parsed["type"] == "chat"
        assert parsed["chat_id"] == "19:abc@thread.v2"
        assert parsed["message_id"] == "msg-001"

    def test_channel_notification_parsed_as_channel(self):
        notif = _channel_notification("team-1", "19:chan@thread.tacv2", "msg-002")
        parsed = parse_notification_resource(notif)
        assert parsed is not None
        assert parsed["type"] == "channel"
        assert parsed["team_id"] == "team-1"
        assert parsed["channel_id"] == "19:chan@thread.tacv2"
        assert parsed["message_id"] == "msg-002"

    def test_slash_style_resource_path_parsed(self):
        notif = _dm_notification("19:xyz@thread.v2", "msg-003")
        notif["resource"] = "/chats/19:xyz@thread.v2/messages/msg-003"
        parsed = parse_notification_resource(notif)
        assert parsed is not None
        assert parsed["type"] == "chat"
        assert parsed["chat_id"] == "19:xyz@thread.v2"
        assert parsed["message_id"] == "msg-003"

    def test_slash_style_channel_resource_parsed(self):
        notif = _channel_notification("team-2", "19:ch@thread.tacv2", "msg-004")
        notif["resource"] = "/teams/team-2/channels/19:ch@thread.tacv2/messages/msg-004"
        parsed = parse_notification_resource(notif)
        assert parsed is not None
        assert parsed["type"] == "channel"
        assert parsed["team_id"] == "team-2"
        assert parsed["channel_id"] == "19:ch@thread.tacv2"

    def test_non_chatmessage_notification_returns_none(self):
        notif = {
            "resource": "communications/onlineMeetings/meeting-1",
            "resourceData": {"@odata.type": "#Microsoft.Graph.onlineMeeting"},
        }
        assert parse_notification_resource(notif) is None

    def test_empty_resource_returns_none(self):
        assert parse_notification_resource({"resource": "", "resourceData": {}}) is None

    def test_unrecognized_resource_returns_none(self):
        notif = {"resource": "/unknown/resource/path", "resourceData": {
            "@odata.type": "#Microsoft.Graph.chatMessage"}}
        assert parse_notification_resource(notif) is None


# ---- extract_sender / extract_body_text / mentions ----

class TestExtractSender:

    def test_extracts_user_fields(self):
        msg = _chat_message("m-1", "chat-1", "uid-123", "Jane")
        sender = extract_sender(msg)
        assert sender["user_id"] == "uid-123"
        assert sender["user_name"] == "Jane"

    def test_missing_from_returns_empty(self):
        sender = extract_sender({})
        assert sender["user_id"] is None
        assert sender["user_name"] is None

    def test_app_sender_extracted(self):
        msg = {"from": {"application": {"id": "app-001", "displayName": "MyBot"}}}
        sender = extract_sender(msg)
        assert sender["app_id"] == "app-001"
        assert sender["app_name"] == "MyBot"


class TestExtractBodyText:

    def test_plain_text_body(self):
        msg = _chat_message("m-1", "chat-1", body="Hello world")
        assert extract_body_text(msg) == "Hello world"

    def test_html_body_stripped(self):
        msg = _chat_message("m-1", "chat-1", body="<p>Hello <b>world</b></p>",
                             content_type="html")
        assert extract_body_text(msg) == "Hello world"

    def test_html_with_at_mention_preserved(self):
        msg = _chat_message("m-1", "chat-1",
                             body='<at id="0">aiagent</at> please help',
                             content_type="html")
        assert "aiagent" in extract_body_text(msg)
        assert extract_body_text(msg) == "aiagent please help"

    def test_html_with_br_tags(self):
        msg = _chat_message("m-1", "chat-1",
                             body="Line1<br>Line2<br/>Line3", content_type="html")
        text = extract_body_text(msg)
        assert "Line1" in text and "Line2" in text and "Line3" in text

    def test_empty_body(self):
        assert extract_body_text({"body": {"content": ""}}) == ""
        assert extract_body_text({}) == ""


class TestMentionsIncludeAccount:

    def test_mention_with_matching_user_id(self):
        msg = _chat_message("m-1", "chat-1",
                             mentions=[{
                                 "id": 0, "mentionText": "aiagent",
                                 "mentioned": {"user": {"id": "aiagent-uid-001"}},
                             }])
        assert mentions_include_account(msg, "aiagent-uid-001")

    def test_mention_with_non_matching_user_id(self):
        msg = _chat_message("m-1", "chat-1",
                             mentions=[{
                                 "id": 0, "mentionText": "someone",
                                 "mentioned": {"user": {"id": "other-uid"}},
                             }])
        assert not mentions_include_account(msg, "aiagent-uid-001")

    def test_no_mentions(self):
        assert not mentions_include_account(_chat_message("m", "c"), "aiagent-uid")

    def test_empty_account_id_returns_false(self):
        assert not mentions_include_account(_chat_message("m", "c"), "")


class TestIsSelfMessage:

    def test_same_user_id_is_self(self):
        msg = _chat_message("m-1", "chat-1", sender_id="aiagent-uid-001")
        assert is_self_message(msg, "aiagent-uid-001")

    def test_different_user_id_is_not_self(self):
        msg = _chat_message("m-1", "chat-1", sender_id="user-002")
        assert not is_self_message(msg, "aiagent-uid-001")

    def test_same_upn_is_self(self):
        msg = _chat_message("m-1", "chat-1", sender_id="uid-xxx",
                             sender_name="aiagent@kirin.co.kr")
        assert is_self_message(msg, "uid-xxx", account_upn="aiagent@kirin.co.kr")

    def test_different_upn_is_not_self(self):
        msg = _chat_message("m-1", "chat-1", sender_name="someone@kirin.co.kr")
        assert not is_self_message(msg, "aiagent-uid-001", "aiagent@kirin.co.kr")


# ---- build_fetch_path ----

class TestBuildFetchPath:

    def test_chat_path(self):
        parsed = {"type": "chat", "chat_id": "19:abc@thread.v2", "message_id": "msg-1"}
        path = build_fetch_path(parsed)
        assert path == "/chats/19:abc@thread.v2/messages/msg-1"

    def test_channel_path(self):
        parsed = {"type": "channel", "team_id": "team-1",
                  "channel_id": "19:ch@thread.tacv2", "message_id": "msg-2"}
        path = build_fetch_path(parsed)
        assert path == "/teams/team-1/channels/19:ch@thread.tacv2/messages/msg-2"


# ---- Core adapter extension: fan-out + send_fn ----

class TestAdapterExtension:

    def _make_adapter(self, **extra) -> MSGraphWebhookAdapter:
        defaults = {"host": "127.0.0.1", "client_state": "expected"}
        defaults.update(extra)
        return MSGraphWebhookAdapter(PlatformConfig(enabled=True, extra=defaults))

    @pytest.mark.anyio
    async def test_unclaimed_notification_reaches_primary_scheduler(self):
        adapter = self._make_adapter()
        primary_called = []
        additional_called = []

        async def _primary(notif, event):
            primary_called.append((notif, event))

        async def _additional(notif, event):
            additional_called.append(notif)
            return False

        adapter.set_notification_scheduler(_primary)
        adapter.add_notification_scheduler(_additional)
        notif = {
            "id": "n1", "subscriptionId": "s1", "changeType": "created",
            "resource": "communications/onlineMeetings/m", "clientState": "expected",
        }
        assert adapter._ingest_notification(notif) == "accepted"
        await asyncio.sleep(0.05)
        assert len(additional_called) == 1
        assert len(primary_called) == 1

    @pytest.mark.anyio
    async def test_claimed_notification_does_not_dispatch_twice(self):
        adapter = self._make_adapter()
        primary_called = []

        async def _primary(notif, event):
            primary_called.append(notif)

        async def _claim(_notif, _event):
            return True

        adapter.set_notification_scheduler(_primary)
        adapter.add_notification_scheduler(_claim)
        notif = {
            "id": "n2", "subscriptionId": "s1", "changeType": "created",
            "resource": "chats('c')/messages('m')", "clientState": "expected",
        }
        assert adapter._ingest_notification(notif) == "accepted"
        await asyncio.sleep(0.05)
        assert primary_called == []

    @pytest.mark.anyio
    async def test_send_fn_delegation(self):
        adapter = self._make_adapter()
        send_results: list[tuple[str, str]] = []

        async def _fake_send(*, chat_id, content, reply_to=None, metadata=None):
            send_results.append((chat_id, content))
            return SendResult(success=True, message_id="reply-1")

        adapter.set_send_fn(_fake_send)
        result = await adapter.send(chat_id="test-chat", content="hello reply",
                                     reply_to="msg-1", metadata={"foo": "bar"})
        assert result.success
        assert result.message_id == "reply-1"
        assert len(send_results) == 1
        assert send_results[0] == ("test-chat", "hello reply")

    @pytest.mark.anyio
    async def test_send_without_send_fn_logs_and_succeeds(self):
        adapter = self._make_adapter()
        result = await adapter.send(chat_id="test", content="hi")
        assert result.success
        assert result.message_id is None


# ---- End-to-end intake pipeline ----

class TestIntakePipeline:

    def _make_intake(self, fake_client: FakeGraphClient,
                      account_user_id: str = "aiagent-uid-001") -> tuple[TeamsAccountIntake, FakeAdapter]:
        adapter = FakeAdapter()
        intake = TeamsAccountIntake(
            adapter=adapter, graph_client=fake_client, account_user_id=account_user_id)
        return intake, adapter

    @pytest.mark.anyio
    async def test_dm_message_dispatched_to_hermes(self):
        chat_id = "19:dm-test@thread.v2"
        msg_id = "msg-dm-001"
        notif = _dm_notification(chat_id, msg_id)
        msg = _chat_message(msg_id, chat_id, sender_id="user-001",
                            sender_name="Alice", body="Hello aiagent, can you help?")
        client = FakeGraphClient({f"/chats/{chat_id}/messages/{msg_id}": msg})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 1
        event = adapter.dispatched[0]
        assert event.text == "Hello aiagent, can you help?"
        assert event.user_id == "user-001"
        assert event.user_name == "Alice"
        assert event.source.chat_type == "dm"
        assert event.source.chat_id == chat_id

    @pytest.mark.anyio
    async def test_channel_message_with_mention_dispatched(self):
        team_id = "team-abc"
        channel_id = "19:chan@thread.tacv2"
        msg_id = "msg-ch-001"
        notif = _channel_notification(team_id, channel_id, msg_id)
        msg = _channel_message(
            msg_id, sender_id="user-bob", sender_name="Bob",
            body="Hey <at id='0'>aiagent</at> what's up?",
            mentions=[{
                "id": 0, "mentionText": "aiagent",
                "mentioned": {"user": {"id": "aiagent-uid-001"}},
            }])
        client = FakeGraphClient(
            {f"/teams/{team_id}/channels/{channel_id}/messages/{msg_id}": msg})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 1
        event = adapter.dispatched[0]
        assert event.source.chat_type == "channel"
        assert event.source.thread_id == msg_id

    @pytest.mark.anyio
    async def test_channel_message_without_mention_filtered_out(self):
        team_id = "team-abc"
        channel_id = "19:chan@thread.tacv2"
        msg_id = "msg-ch-002"
        notif = _channel_notification(team_id, channel_id, msg_id)
        msg = _channel_message(msg_id, sender_id="user-bob", body="just chatting")
        client = FakeGraphClient(
            {f"/teams/{team_id}/channels/{channel_id}/messages/{msg_id}": msg})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 0

    @pytest.mark.anyio
    async def test_self_message_filtered_out(self):
        chat_id = "19:self-test@thread.v2"
        msg_id = "msg-self-001"
        notif = _dm_notification(chat_id, msg_id)
        # Sender is aiagent itself
        msg = _chat_message(msg_id, chat_id, sender_id="aiagent-uid-001",
                            sender_name="aiagent@kirin.co.kr", body="my own reply")
        client = FakeGraphClient({f"/chats/{chat_id}/messages/{msg_id}": msg})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 0

    @pytest.mark.anyio
    async def test_non_chatmessage_notification_skipped(self):
        notif = {
            "id": "n-meeting", "subscriptionId": "s-m",
            "changeType": "updated",
            "resource": "communications/onlineMeetings/meeting-1",
            "resourceData": {"@odata.type": "#Microsoft.Graph.onlineMeeting"},
            "clientState": "expected",
        }
        client = FakeGraphClient({})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 0
        assert len(client.get_calls) == 0

    @pytest.mark.anyio
    async def test_empty_body_filtered_out(self):
        chat_id = "19:empty@thread.v2"
        msg_id = "msg-empty-001"
        notif = _dm_notification(chat_id, msg_id)
        msg = _chat_message(msg_id, chat_id, body="")
        client = FakeGraphClient({f"/chats/{chat_id}/messages/{msg_id}": msg})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 0

    @pytest.mark.anyio
    async def test_fetch_error_swallows_and_does_not_dispatch(self):
        chat_id = "19:err@thread.v2"
        msg_id = "msg-err-001"
        notif = _dm_notification(chat_id, msg_id)
        client = FakeGraphClient(
            {f"/chats/{chat_id}/messages/{msg_id}": Exception("Graph 403")})
        intake, adapter = self._make_intake(client)
        await intake.process_notification(notif, None)
        assert len(adapter.dispatched) == 0


# ---- Graph reply routing ----

class TestGraphReplyRouting:

    @pytest.mark.anyio
    async def test_dm_reply_posted_to_chat(self):
        client = FakeGraphClient()
        parsed = {"type": "chat", "chat_id": "19:dm@thread.v2", "message_id": "m-1"}
        result = await send_graph_reply(client, "19:dm@thread.v2", "reply text",
                                         parsed=parsed)
        assert result.success
        assert len(client.post_calls) == 1
        path, body = client.post_calls[0]
        assert path == "/chats/19:dm@thread.v2/messages"
        assert body["body"]["content"] == "reply text"
        assert body["body"]["contentType"] == "text"

    @pytest.mark.anyio
    async def test_channel_reply_posted_to_channel(self):
        client = FakeGraphClient()
        parsed = {"type": "channel", "team_id": "team-1",
                  "channel_id": "19:ch@thread.tacv2", "message_id": "m-2"}
        result = await send_graph_reply(client, "team-1/19:ch@thread.tacv2",
                                         "channel reply", parsed=parsed,
                                         reply_to="m-2")
        assert result.success
        assert len(client.post_calls) == 1
        path, body = client.post_calls[0]
        assert path == "/teams/team-1/channels/19:ch@thread.tacv2/messages/m-2/replies"
        assert "replyToId" not in body

    @pytest.mark.anyio
    async def test_reply_without_parsed_infers_from_chat_id(self):
        client = FakeGraphClient()
        result = await send_graph_reply(client, "team-2/19:ch2@thread.tacv2",
                                         "inferred reply", parsed=None)
        assert result.success
        path, _ = client.post_calls[0]
        assert path == "/teams/team-2/channels/19:ch2@thread.tacv2/messages"

    @pytest.mark.anyio
    async def test_reply_without_parsed_dm_chat_id(self):
        client = FakeGraphClient()
        result = await send_graph_reply(client, "19:justdm@thread.v2",
                                         "dm reply", parsed=None)
        assert result.success
        path, _ = client.post_calls[0]
        assert path == "/chats/19:justdm@thread.v2/messages"

    @pytest.mark.anyio
    async def test_reply_failure_returns_unsuccessful(self):
        client = FakeGraphClient(
            {"/chats/19:fail@thread.v2/messages": Exception("Graph 403")})
        result = await send_graph_reply(client, "19:fail@thread.v2",
                                         "reply", parsed=None)
        assert not result.success
        assert result.error is not None


# ---- send_fn integration ----

class TestSendFnIntegration:

    @pytest.mark.anyio
    async def test_make_send_fn_routes_via_metadata(self):
        client = FakeGraphClient()
        adapter = FakeAdapter()
        intake = TeamsAccountIntake(
            adapter=adapter, graph_client=client, account_user_id="aiagent-1")
        send_fn = intake.make_send_fn()
        adapter.set_send_fn(send_fn)

        # Simulate the send_fn being called with metadata carrying the parsed routing.
        parsed = {"type": "chat", "chat_id": "19:routed@thread.v2", "message_id": "m-1"}
        result = await send_fn(chat_id="19:routed@thread.v2", content="routed reply",
                                metadata={"_teams_intake_parsed": parsed})
        assert result.success
        path, _ = client.post_calls[0]
        assert path == "/chats/19:routed@thread.v2/messages"

    @pytest.mark.anyio
    async def test_send_fn_without_metadata_uses_route_learned_at_ingest(self):
        client = FakeGraphClient({
            "/teams/team-1/channels/19:chan@thread.tacv2/messages/m-1":
                _channel_message(
                    "m-1", mentions=[{"mentioned": {"user": {"id": "aiagent-1"}}}])
        })
        adapter = FakeAdapter()
        intake = TeamsAccountIntake(
            adapter=adapter, graph_client=client, account_user_id="aiagent-1")
        await intake.process_notification(
            _channel_notification("team-1", "19:chan@thread.tacv2", "m-1"), None)
        result = await intake.make_send_fn()(
            chat_id="team-1/19:chan@thread.tacv2", content="test", metadata=None)
        assert result.success
        path, _ = client.post_calls[0]
        assert path == "/teams/team-1/channels/19:chan@thread.tacv2/messages/m-1/replies"


# ---- _strip_html ----

class TestStripHtml:

    def test_simple_html(self):
        assert _strip_html("<p>Hello</p>") == "Hello"

    def test_at_mention_preserved(self):
        assert _strip_html('<at id="0">aiagent</at> help me') == "aiagent help me"

    def test_entities_decoded(self):
        assert _strip_html("a&nbsp;&amp;b") == "a &b"

    def test_br_converted_to_newline(self):
        text = _strip_html("a<br>b<br/>c")
        assert "a" in text and "b" in text and "c" in text
