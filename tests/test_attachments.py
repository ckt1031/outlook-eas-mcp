"""Credential-independent regression tests for ActiveSync Outlook attachments."""

import base64
import xml.etree.ElementTree as ET
from pathlib import Path
from unittest.mock import AsyncMock

import httpx
import pytest

from outlook_eas_mcp import server
from outlook_eas_mcp.eas import attachments
from outlook_eas_mcp.eas.session import ActiveSyncError, ActiveSyncSession
from outlook_eas_mcp.eas.wbxml import decode_wbxml, encode_wbxml, make_element
from outlook_eas_mcp.models import (
    AttachmentPage,
    AttachmentSummary,
    DownloadedAttachment,
)


def make_api(handler) -> ActiveSyncSession:
    api = ActiveSyncSession(access_token="test-token")
    api.client = httpx.AsyncClient(transport=httpx.MockTransport(handler))
    return api


def wbxml_response(root: ET.Element) -> httpx.Response:
    return httpx.Response(200, content=encode_wbxml(root))


def provision_response() -> httpx.Response:
    return wbxml_response(
        make_element(
            "Provision",
            "Provision",
            None,
            make_element("Provision", "Status", "1"),
        )
    )


def attachment_element(
    *,
    file_ref: str = "attachment-id",
    name: str = "report.pdf",
    content_type: str = "application/pdf",
    size: int = 3,
    method: str = "1",
    is_inline: str = "0",
    content_id: str | None = None,
) -> ET.Element:
    children = [
        make_element("AirSyncBase", "DisplayName", name),
        make_element("AirSyncBase", "FileReference", file_ref),
        make_element("AirSyncBase", "Method", method),
        make_element("AirSyncBase", "EstimatedDataSize", str(size)),
        make_element("AirSyncBase", "ContentType", content_type),
        make_element("AirSyncBase", "IsInline", is_inline),
    ]
    if content_id is not None:
        children.append(make_element("AirSyncBase", "ContentId", content_id))
    return make_element("AirSyncBase", "Attachment", None, *children)


def message_fetch_response(*attachments: ET.Element) -> httpx.Response:
    return wbxml_response(
        make_element(
            "ItemOperations",
            "ItemOperations",
            None,
            make_element("ItemOperations", "Status", "1"),
            make_element(
                "ItemOperations",
                "Response",
                None,
                make_element(
                    "ItemOperations",
                    "Fetch",
                    None,
                    make_element("ItemOperations", "Status", "1"),
                    make_element(
                        "ItemOperations",
                        "Properties",
                        None,
                        make_element("Email", "Subject", "Test subject"),
                        make_element("AirSyncBase", "Attachments", None, *attachments),
                    ),
                ),
            ),
        )
    )


def attachment_fetch_response(
    content: bytes, *, content_type: str = "application/pdf"
) -> httpx.Response:
    return wbxml_response(
        make_element(
            "ItemOperations",
            "ItemOperations",
            None,
            make_element("ItemOperations", "Status", "1"),
            make_element(
                "ItemOperations",
                "Response",
                None,
                make_element(
                    "ItemOperations",
                    "Fetch",
                    None,
                    make_element("ItemOperations", "Status", "1"),
                    make_element(
                        "ItemOperations",
                        "Properties",
                        None,
                        make_element("AirSyncBase", "ContentType", content_type),
                        make_element(
                            "ItemOperations",
                            "Data",
                            base64.b64encode(content).decode("ascii"),
                        ),
                    ),
                ),
            ),
        )
    )


@pytest.mark.asyncio
async def test_reference_download_rejected(tmp_path: Path) -> None:
    item_ops_requests: list[ET.Element] = []

    def handler(request: httpx.Request) -> httpx.Response:
        cmd = request.url.params["Cmd"]
        if cmd == "Provision":
            return provision_response()
        item_ops_requests.append(decode_wbxml(request.content))
        return message_fetch_response(
            attachment_element(file_ref="att-ref", method="7")
        )

    async with make_api(handler) as api:
        with pytest.raises(ActiveSyncError, match="reference"):
            await attachments.fetch_attachment(
                api, "folder:msg", "att-ref", output_dir=tmp_path
            )

    assert len(item_ops_requests) == 1
    assert list(tmp_path.iterdir()) == []


@pytest.mark.asyncio
async def test_mcp_forwarding_and_registration(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:

    api = AsyncMock()
    api.__aenter__.return_value = api
    page = AttachmentPage(
        attachments=[
            AttachmentSummary(
                id="attachment-id",
                name="report.pdf",
                content_type="application/pdf",
                size_bytes=3,
                is_inline=False,
                attachment_type="file",
            )
        ]
    )
    download = DownloadedAttachment(
        file_path=str(tmp_path / "report.pdf"),
        file_uri=(tmp_path / "report.pdf").as_uri(),
        name="report.pdf",
        content_type="application/pdf",
        size_bytes=3,
    )
    monkeypatch.setattr(attachments, "list_attachments", api.list_attachments)
    monkeypatch.setattr(attachments, "fetch_attachment", api.fetch_attachment)
    api.list_attachments.return_value = page
    api.fetch_attachment.return_value = download
    monkeypatch.setattr(server, "ActiveSyncSession", lambda: api)

    assert await server.outlook_list_attachments("folder:msg") == page
    api.list_attachments.assert_awaited_once_with(api, "folder:msg")
    assert (
        await server.outlook_fetch_attachment("folder:msg", "attachment-id") == download
    )
    api.fetch_attachment.assert_awaited_once_with(api, "folder:msg", "attachment-id")

    tools = await server.mcp.list_tools()
    names = {tool.name for tool in tools}
    assert {"outlook_list_attachments", "outlook_fetch_attachment"} <= names


@pytest.mark.asyncio
async def test_list_attachments() -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        cmd = request.url.params["Cmd"]
        if cmd == "Provision":
            return provision_response()
        assert cmd == "ItemOperations"
        body = decode_wbxml(request.content)
        assert body.findtext("Fetch/CollectionId") == "folder"
        assert body.findtext("Fetch/ServerId") == "msg"
        return message_fetch_response(
            attachment_element(),
            attachment_element(
                file_ref="inline-id",
                name="logo.png",
                content_type="image/png",
                size=12,
                is_inline="1",
                content_id="logo@cid",
            ),
        )

    async with make_api(handler) as api:
        page = await attachments.list_attachments(api, "folder:msg")

    assert [item.id for item in page.attachments] == ["attachment-id", "inline-id"]
    assert page.attachments[0].name == "report.pdf"
    assert page.attachments[0].is_inline is False
    assert page.attachments[1].is_inline is True
    assert page.attachments[1].content_id == "logo@cid"


@pytest.mark.asyncio
async def test_download_attachment(tmp_path: Path) -> None:
    content = b"\x00\xff\x01"

    def handler(request: httpx.Request) -> httpx.Response:
        cmd = request.url.params["Cmd"]
        if cmd == "Provision":
            return provision_response()
        body = decode_wbxml(request.content)
        if body.findtext("Fetch/FileReference") == "attachment-id":
            return attachment_fetch_response(content)
        return message_fetch_response(attachment_element())

    async with make_api(handler) as api:
        result = await attachments.fetch_attachment(
            api, "folder:msg", "attachment-id", output_dir=tmp_path
        )

    downloaded = Path(result.file_path)
    assert downloaded.is_relative_to(tmp_path.resolve())
    assert downloaded.read_bytes() == content
    assert result.name == "report.pdf"
    assert result.content_type == "application/pdf"
    assert result.size_bytes == len(content)


@pytest.mark.asyncio
async def test_download_size_limit(tmp_path: Path) -> None:
    item_ops_requests: list[ET.Element] = []

    def handler_metadata_limit(request: httpx.Request) -> httpx.Response:
        if request.url.params["Cmd"] == "Provision":
            return provision_response()
        item_ops_requests.append(decode_wbxml(request.content))
        return message_fetch_response(attachment_element(size=10))

    async with make_api(handler_metadata_limit) as api:
        with pytest.raises(ValueError, match="exceeds limit"):
            await attachments.fetch_attachment(
                api, "folder:msg", "attachment-id", output_dir=tmp_path, max_bytes=5
            )
    assert len(item_ops_requests) == 1
    assert list(tmp_path.iterdir()) == []

    def handler_payload_limit(request: httpx.Request) -> httpx.Response:
        if request.url.params["Cmd"] == "Provision":
            return provision_response()
        body = decode_wbxml(request.content)
        if body.findtext("Fetch/FileReference") == "attachment-id":
            return attachment_fetch_response(b"abcdef")
        return message_fetch_response(attachment_element(size=1))

    async with make_api(handler_payload_limit) as api:
        with pytest.raises(ValueError, match="exceeds limit"):
            await attachments.fetch_attachment(
                api, "folder:msg", "attachment-id", output_dir=tmp_path, max_bytes=5
            )
    assert list(tmp_path.iterdir()) == []
