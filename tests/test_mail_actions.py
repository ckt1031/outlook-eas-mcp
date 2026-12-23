import base64
import xml.etree.ElementTree as ET
from email import message_from_bytes
from unittest.mock import AsyncMock

import pytest

from outlook_eas_mcp.eas import messages, send
from outlook_eas_mcp.eas.session import ActiveSyncError, ActiveSyncSession
from outlook_eas_mcp.eas.wbxml import decode_wbxml, encode_wbxml
from outlook_eas_mcp.server import mcp

pytestmark = pytest.mark.asyncio


class Mailbox(ActiveSyncSession):
    def __init__(self, *responses: str):
        super().__init__(access_token="test")
        self._provisioned = True
        self.responses = iter(responses)
        self.requests: list[ET.Element] = []

    async def post_wbxml(self, cmd: str, body: ET.Element) -> ET.Element | None:
        request = decode_wbxml(encode_wbxml(body))
        assert request.tag == cmd
        self.requests.append(request)
        response = next(self.responses)
        return ET.fromstring(response) if response else None


FOLDERS = """<FolderSync><Status>1</Status><SyncKey>key</SyncKey><Changes>
<Add><ServerId>4</ServerId><DisplayName>Trash</DisplayName><Type>4</Type></Add>
<Add><ServerId>7</ServerId><DisplayName>Old</DisplayName><ParentId>2</ParentId><Type>12</Type></Add>
</Changes></FolderSync>"""
SYNC = """<Sync><Collections><Collection><Status>1</Status><SyncKey>key</SyncKey>
</Collection></Collections></Sync>"""


async def test_move_to_deleted():
    async with Mailbox(
        FOLDERS,
        """<MoveItems><Response><SrcMsgId>2:9</SrcMsgId>
    <Status>3</Status><DstMsgId>4:8</DstMsgId></Response></MoveItems>""",
    ) as session:
        result = await messages.move_message(session, "2:2:9", "deleted")
        assert result.message_id == "4:4:8"
        request = session.requests[-1]
        assert request.findtext("Move/SrcFldId") == "2"
        assert request.findtext("Move/SrcMsgId") == "2:9"
        assert request.findtext("Move/DstFldId") == "4"


async def test_move_failures():
    async with Mailbox(
        "<MoveItems><Response><Status>1</Status></Response></MoveItems>"
    ) as session:
        with pytest.raises(ValueError):
            await messages.move_message(session, "long-id", "4")
        with pytest.raises(ValueError):
            await messages.move_message(session, "4:9", "4")
        with pytest.raises(ActiveSyncError, match="status 1"):
            await messages.move_message(session, "2:9", "4")
        assert len(session.requests) == 1


@pytest.mark.parametrize(
    ("read", "flag", "categories", "path", "expected"),
    [
        (False, None, None, "Read", "0"),
        (None, True, None, "Flag/Status", "2"),
        (None, False, None, "Flag", ""),
        (None, None, ["Work"], "Categories/Category", "Work"),
        (None, None, [], "Categories", ""),
    ],
)
async def test_flags(read, flag, categories, path, expected):
    async with Mailbox(SYNC, SYNC) as session:
        await messages.set_message_flags(
            session, "2:9", is_read=read, is_flagged=flag, categories=categories
        )
        data = session.requests[-1].find(".//Change/ApplicationData")
        assert data is not None and len(data) == 1
        assert data.findtext(path) == expected
        model = messages.parse_full_message(data, message_id="2:9", folder_id="2")
        assert model.is_flagged == flag
        assert model.is_read == read
        assert model.categories == (categories or [])


async def test_flag_error():
    async with Mailbox(
        SYNC,
        SYNC.replace(
            "</Collection>",
            "<Responses><Change><Status>8</Status></Change></Responses></Collection>",
        ),
    ) as session:
        with pytest.raises(ValueError):
            await messages.set_message_flags(
                session, "2:9", is_read=True, is_flagged=True
            )
        with pytest.raises(ActiveSyncError, match="item status 8"):
            await messages.set_message_flags(session, "2:9", is_read=True)


async def test_folder_changes():
    async with Mailbox(
        FOLDERS,
        "<FolderCreate><Status>1</Status><ServerId>8</ServerId></FolderCreate>",
        FOLDERS,
        "<FolderUpdate><Status>1</Status></FolderUpdate>",
        FOLDERS,
    ) as session:
        new = await session.save_mail_folder("New", parent_folder_id="7")
        assert new.id == "8"
        assert session.requests[-1].findtext("Type") == "12"
        assert session.requests[-1].findtext("SyncKey") == "key"
        renamed = await session.save_mail_folder("Renamed", folder_id="7")
        assert renamed.id == "7"
        assert session.requests[-1].findtext("ParentId") == "2"
        with pytest.raises(ValueError):
            await session.save_mail_folder("Trash", folder_id="4")


@pytest.mark.parametrize("action", ["reply", "reply_all", "forward"])
async def test_smart_send(monkeypatch, action):
    source = "long-id" if action == "forward" else "2:2:9"
    original = messages.parse_full_message(
        ET.fromstring("""<Properties>
    <Subject>RE: Plans</Subject><From>from@example.org</From>
    <ReplyTo>reply@example.org</ReplyTo><To>me@example.org, friend@example.org</To>
    <Cc>FRIEND@example.org, other@example.org</Cc><Bcc>hidden@example.org</Bcc>
    </Properties>"""),
        message_id=source,
        folder_id="2",
    )
    monkeypatch.setattr(send, "get_message", AsyncMock(return_value=original))
    monkeypatch.setattr(send, "extract_user_from_token", lambda _: "ME@example.org")
    async with Mailbox("") as session:
        await send.respond_to_message(
            session,
            source,
            "Hello",
            action=action,
            to=["new@example.org"] if action == "forward" else None,
            save_to_sent_items=False,
        )
        (request,) = session.requests
        assert request.find("SaveInSentItems") is None
        assert request.find("ReplaceMime") is None
        mime = message_from_bytes(base64.b64decode(request.findtext("Mime") or ""))
        assert mime["Bcc"] is None
        assert mime["Cc"] == (
            "friend@example.org, other@example.org" if action == "reply_all" else None
        )
        if action == "forward":
            assert request.tag == "SmartForward"
            assert request.findtext("Source/LongId") == source
            assert mime["To"] == "new@example.org"
        else:
            assert request.tag == "SmartReply"
            assert request.findtext("Source/FolderId") == "2"
            assert request.findtext("Source/ItemId") == "2:9"
            assert mime["To"] == "reply@example.org"
            assert mime["Subject"] == "RE: Plans"


async def test_registered_writes():
    tools = {tool.name: tool for tool in await mcp.list_tools()}
    for name in (
        "reply_message",
        "forward_message",
        "move_message",
        "delete_message",
        "set_message_flags",
        "create_mail_folder",
        "rename_mail_folder",
    ):
        annotations = tools["outlook_" + name].annotations
        assert annotations and annotations.read_only_hint is False
