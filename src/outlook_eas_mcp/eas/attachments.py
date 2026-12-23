from __future__ import annotations

import base64
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Literal

from outlook_eas_mcp.models import (
    AttachmentPage,
    AttachmentSummary,
    DownloadedAttachment,
)

from .messages import fetch_message_properties, parse_bool_flag
from .mime import DEFAULT_MAX_ATTACHMENT_BYTES, sanitize_attachment_filename
from .session import ActiveSyncError, ActiveSyncSession
from .wbxml import make_element


def parse_attachments(properties: ET.Element) -> list[AttachmentSummary]:
    attachments: list[AttachmentSummary] = []
    for item in properties.findall("Attachments/Attachment"):
        file_ref = item.findtext("FileReference")
        if not file_ref:
            continue
        method = item.findtext("Method")
        if method == "5":
            attachment_type: Literal["file", "item", "reference"] = "item"
        elif method in ("3", "7"):
            attachment_type = "reference"
        else:
            attachment_type = "file"

        raw_size = item.findtext("EstimatedDataSize")
        size_bytes = int(raw_size) if raw_size and raw_size.isdigit() else None
        attachments.append(
            AttachmentSummary(
                id=file_ref,
                name=item.findtext("DisplayName"),
                content_type=item.findtext("ContentType"),
                size_bytes=size_bytes,
                is_inline=parse_bool_flag(item.findtext("IsInline")),
                content_id=item.findtext("ContentId"),
                attachment_type=attachment_type,
            )
        )
    return attachments


async def fetch_attachment_bytes(
    session: ActiveSyncSession,
    attachment_id: str,
    *,
    max_bytes: int = DEFAULT_MAX_ATTACHMENT_BYTES,
) -> tuple[bytes, str | None]:
    request = make_element(
        "ItemOperations",
        "ItemOperations",
        None,
        make_element(
            "ItemOperations",
            "Fetch",
            None,
            make_element("ItemOperations", "Store", "Mailbox"),
            make_element("AirSyncBase", "FileReference", attachment_id),
        ),
    )
    response = await session.post_wbxml("ItemOperations", request)
    if response is None:
        raise ActiveSyncError(
            "ItemOperations attachment fetch returned an empty response"
        )

    root_status = response.findtext("Status")
    fetch_el = response.find("Response/Fetch")
    fetch_status = fetch_el.findtext("Status") if fetch_el is not None else None
    if root_status != "1" or fetch_el is None or fetch_status != "1":
        raise ActiveSyncError(
            f"Attachment fetch failed for {attachment_id} "
            f"(root={root_status}, fetch={fetch_status})"
        )

    properties = fetch_el.find("Properties")
    data_el = properties.find("Data") if properties is not None else None
    if properties is None or data_el is None:
        raise ActiveSyncError(
            f"Attachment fetch response for {attachment_id} had no Data"
        )

    raw_b64 = data_el.text or ""
    data = base64.b64decode(raw_b64) if raw_b64 else b""
    if len(data) > max_bytes:
        raise ValueError(
            f"Attachment size ({len(data)} bytes) exceeds limit ({max_bytes} bytes)"
        )
    return data, properties.findtext("ContentType")


async def list_attachments(
    session: ActiveSyncSession, message_id: str
) -> AttachmentPage:
    """List attachment metadata for a message without downloading content."""
    cleaned_id = message_id.strip()
    if not cleaned_id:
        raise ValueError("message_id must not be empty")

    await session.ensure_provisioned()
    properties, _ = await fetch_message_properties(session, cleaned_id)
    return AttachmentPage(attachments=parse_attachments(properties))


async def fetch_attachment(
    session: ActiveSyncSession,
    message_id: str,
    attachment_id: str,
    *,
    output_dir: str | Path | None = None,
    max_bytes: int = DEFAULT_MAX_ATTACHMENT_BYTES,
) -> DownloadedAttachment:
    """Download a file attachment from a message and save it locally."""
    cleaned_message_id = message_id.strip()
    cleaned_attachment_id = attachment_id.strip()
    if not cleaned_message_id:
        raise ValueError("message_id must not be empty")
    if not cleaned_attachment_id:
        raise ValueError("attachment_id must not be empty")

    page = await list_attachments(session, cleaned_message_id)
    attachment = next(
        (item for item in page.attachments if item.id == cleaned_attachment_id),
        None,
    )
    if attachment is None:
        raise ActiveSyncError(
            f"Attachment {cleaned_attachment_id} not found on message {cleaned_message_id}"
        )
    if attachment.attachment_type != "file":
        raise ActiveSyncError(
            f"Fetching {attachment.attachment_type} attachments is not supported"
        )
    if attachment.size_bytes is not None and attachment.size_bytes > max_bytes:
        raise ValueError(
            f"Attachment size ({attachment.size_bytes} bytes) exceeds limit ({max_bytes} bytes)"
        )

    data, fetched_content_type = await fetch_attachment_bytes(
        session, cleaned_attachment_id, max_bytes=max_bytes
    )

    safe_name = sanitize_attachment_filename(attachment.name)
    base_dir = (
        Path(output_dir).expanduser().resolve()
        if output_dir is not None
        else Path(tempfile.gettempdir()) / "outlook-eas-mcp" / "attachments"
    )
    base_dir.mkdir(parents=True, exist_ok=True)
    target_dir = Path(tempfile.mkdtemp(prefix="att_", dir=base_dir))
    dest_path = target_dir / safe_name
    dest_path.write_bytes(data)

    return DownloadedAttachment(
        file_path=str(dest_path),
        file_uri=dest_path.as_uri(),
        name=safe_name,
        content_type=fetched_content_type or attachment.content_type,
        size_bytes=len(data),
    )
