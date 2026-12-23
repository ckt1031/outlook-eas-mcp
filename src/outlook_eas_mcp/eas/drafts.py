from __future__ import annotations

import base64
import xml.etree.ElementTree as ET
from collections.abc import Sequence
from pathlib import Path
from typing import Literal
from uuid import uuid4

import httpx

from outlook_eas_mcp.models import (
    AttachmentFile,
    AttachmentUploadItem,
    AttachmentUploadResult,
    Message,
    Recipient,
)

from .attachments import list_attachments, parse_attachments
from .messages import fetch_message_properties, get_message, parse_full_message
from .mime import (
    DEFAULT_MAX_ATTACHMENT_BYTES,
    format_recipients,
    read_local_attachment,
    sanitize_attachment_filename,
)
from .session import ActiveSyncError, ActiveSyncSession
from .wbxml import make_element


def _build_draft_application_data(
    *,
    to: Sequence[Recipient | str] | None = None,
    cc: Sequence[Recipient | str] | None = None,
    bcc: Sequence[Recipient | str] | None = None,
    subject: str | None = None,
    body: str | None = None,
    body_format: Literal["text", "html"] | None = None,
    include_empty_recipients: bool = False,
) -> ET.Element:
    children: list[ET.Element] = []
    for namespace, tag, value in (
        ("Email", "To", to),
        ("Email", "Cc", cc),
        ("Email2", "Bcc", bcc),
    ):
        if value is not None:
            formatted = format_recipients(value)
            if formatted or include_empty_recipients:
                children.append(make_element(namespace, tag, formatted))

    if subject is not None:
        children.append(make_element("Email", "Subject", subject))

    if body is not None:
        if body_format not in ("text", "html"):
            raise ValueError("body_format must be 'text' or 'html'")
        body_type = "2" if body_format == "html" else "1"
        children.append(
            make_element(
                "AirSyncBase",
                "Body",
                None,
                make_element("AirSyncBase", "Type", body_type),
                make_element("AirSyncBase", "Data", body),
            )
        )

    return make_element("AirSync", "ApplicationData", None, *children)


async def _sync_draft_command(
    session: ActiveSyncSession,
    collection_id: str,
    command: ET.Element,
    action: str,
    *,
    deletes_as_moves: bool = True,
) -> ET.Element:
    sync_key = await session.initial_sync_key(collection_id)
    request = make_element(
        "AirSync",
        "Sync",
        None,
        make_element(
            "AirSync",
            "Collections",
            None,
            make_element(
                "AirSync",
                "Collection",
                None,
                make_element("AirSync", "SyncKey", sync_key),
                make_element("AirSync", "CollectionId", collection_id),
                make_element(
                    "AirSync",
                    "DeletesAsMoves",
                    "1" if deletes_as_moves else "0",
                ),
                make_element("AirSync", "WindowSize", "100"),
                make_element("AirSync", "Commands", None, command),
            ),
        ),
    )
    response = await session.post_wbxml("Sync", request)
    if response is None:
        raise ActiveSyncError(f"{action} returned an empty Sync response")

    root_status = response.findtext("Status")
    if root_status and root_status != "1":
        raise ActiveSyncError(f"{action} failed with status {root_status}")

    collection = response.find("Collections/Collection")
    if collection is None:
        raise ActiveSyncError(f"{action} response is missing its Collection")

    col_status = collection.findtext("Status")
    if col_status != "1":
        raise ActiveSyncError(f"{action} failed with collection status {col_status}")
    return collection


async def create_draft(
    session: ActiveSyncSession,
    *,
    to: Sequence[Recipient | str] | None = None,
    cc: Sequence[Recipient | str] | None = None,
    bcc: Sequence[Recipient | str] | None = None,
    subject: str = "",
    body: str = "",
    body_format: Literal["text", "html"] = "text",
) -> Message:
    """Create a new draft message in the Drafts folder."""
    if body_format not in ("text", "html"):
        raise ValueError("body_format must be 'text' or 'html'")

    await session.ensure_provisioned()
    drafts_id = await session.resolve_folder_id("drafts", default_type=3)
    app_data = _build_draft_application_data(
        to=to,
        cc=cc,
        bcc=bcc,
        subject=subject,
        body=body,
        body_format=body_format,
    )
    add_command = make_element(
        "AirSync",
        "Add",
        None,
        make_element("AirSync", "Class", "Email"),
        make_element("AirSync", "ClientId", str(uuid4())),
        app_data,
    )
    collection = await _sync_draft_command(
        session, drafts_id, add_command, "Draft creation"
    )

    add_resp = collection.find("Responses/Add")
    if add_resp is None:
        raise ActiveSyncError(
            "Draft creation response is missing its Add acknowledgement"
        )
    item_status = add_resp.findtext("Status")
    if item_status != "1":
        raise ActiveSyncError(f"Draft creation failed with item status {item_status}")
    server_id = add_resp.findtext("ServerId")
    if not server_id:
        raise ActiveSyncError("Draft creation response is missing its ServerId")

    draft = await get_message(
        session, f"{drafts_id}:{server_id}", body_format=body_format
    )
    if draft.is_draft is None:
        draft.is_draft = True
    return draft


async def resolve_draft_target(
    session: ActiveSyncSession, message_id: str
) -> tuple[str, str, str]:
    cleaned_id = message_id.strip()
    if not cleaned_id:
        raise ValueError("message_id must not be empty")

    collection_id, separator, server_id = cleaned_id.partition(":")
    if not separator or not collection_id or not server_id:
        raise ValueError(
            "Draft message_id must be in '<collection_id>:<server_id>' format"
        )

    await session.ensure_provisioned()
    drafts_id = await session.resolve_folder_id("drafts", default_type=3)
    if collection_id != drafts_id:
        raise ActiveSyncError(f"Message {cleaned_id} is not in the Drafts folder")

    return cleaned_id, collection_id, server_id


async def update_draft(
    session: ActiveSyncSession,
    message_id: str,
    *,
    to: Sequence[Recipient | str] | None = None,
    cc: Sequence[Recipient | str] | None = None,
    bcc: Sequence[Recipient | str] | None = None,
    subject: str | None = None,
    body: str | None = None,
    body_format: Literal["text", "html"] | None = None,
) -> Message:
    """Update supplied fields on an existing draft message."""
    if body_format is not None and body_format not in ("text", "html"):
        raise ValueError("body_format must be 'text' or 'html'")
    if body is not None and body_format is None:
        raise ValueError("body_format is required when body is supplied")
    if to is None and cc is None and bcc is None and subject is None and body is None:
        raise ValueError("At least one mutable field must be supplied")

    cleaned_id, collection_id, server_id = await resolve_draft_target(
        session, message_id
    )
    existing = await get_message(session, cleaned_id)
    if existing.is_draft is False:
        raise ActiveSyncError(f"Message {cleaned_id} is not a draft")

    app_data = _build_draft_application_data(
        to=existing.to or None if to is None else to,
        cc=existing.cc or None if cc is None else cc,
        bcc=existing.bcc or None if bcc is None else bcc,
        subject=existing.subject if subject is None else subject,
        body=body,
        body_format=body_format,
        include_empty_recipients=True,
    )
    change_command = make_element(
        "AirSync",
        "Change",
        None,
        make_element("AirSync", "ServerId", server_id),
        app_data,
    )
    collection = await _sync_draft_command(
        session, collection_id, change_command, "Draft update"
    )

    change_resp = collection.find("Responses/Change")
    if change_resp is not None:
        item_status = change_resp.findtext("Status")
        if item_status is not None and item_status != "1":
            raise ActiveSyncError(f"Draft update failed with item status {item_status}")
        server_id = change_resp.findtext("ServerId") or server_id

    read_format: Literal["text", "html"] = (
        body_format if body is not None and body_format is not None else "text"
    )
    updated = await get_message(
        session, f"{collection_id}:{server_id}", body_format=read_format
    )
    if updated.is_draft is None:
        updated.is_draft = True
    return updated


async def add_attachments(
    session: ActiveSyncSession,
    message_id: str,
    files: Sequence[AttachmentFile | str | Path],
    *,
    max_bytes: int = DEFAULT_MAX_ATTACHMENT_BYTES,
) -> AttachmentUploadResult:
    """Attach one or more local files to an existing saved draft."""
    if not files:
        raise ValueError("At least one attachment file is required")

    cleaned_id, collection_id, server_id = await resolve_draft_target(
        session, message_id
    )
    properties, folder_id = await fetch_message_properties(session, cleaned_id)
    existing = parse_full_message(
        properties, message_id=cleaned_id, folder_id=folder_id
    )
    if existing.is_draft is False:
        raise ActiveSyncError(f"Message {cleaned_id} is not a draft")

    before_ids = {att.id for att in parse_attachments(properties)}
    results: list[AttachmentUploadItem] = []
    valid_entries: list[tuple[int, str, str, bytes]] = []
    add_elements: list[ET.Element] = []

    for entry in files:
        if isinstance(entry, AttachmentFile):
            raw_path = entry.path
            custom_name = entry.name
        else:
            raw_path = str(entry)
            custom_name = None

        fallback_name = sanitize_attachment_filename(custom_name or raw_path)
        try:
            local_attachment = read_local_attachment(
                raw_path, display_name=custom_name, max_bytes=max_bytes
            )
        except (OSError, ValueError) as exc:
            results.append(
                AttachmentUploadItem(
                    name=fallback_name,
                    size_bytes=0,
                    status="failed",
                    error=str(exc),
                )
            )
            continue

        content_type = f"{local_attachment.maintype}/{local_attachment.subtype}"
        result_idx = len(results)
        results.append(
            AttachmentUploadItem(
                name=local_attachment.filename,
                size_bytes=len(local_attachment.data),
                status="attached",
            )
        )
        valid_entries.append(
            (
                result_idx,
                local_attachment.filename,
                content_type,
                local_attachment.data,
            )
        )
        add_elements.append(
            make_element(
                "AirSyncBase",
                "Add",
                None,
                make_element("AirSyncBase", "ClientId", str(uuid4())),
                make_element("AirSyncBase", "Method", "1"),
                make_element("AirSyncBase", "ContentType", content_type),
                make_element(
                    "AirSyncBase",
                    "Content",
                    base64.b64encode(local_attachment.data).decode("ascii"),
                ),
                make_element("AirSyncBase", "DisplayName", local_attachment.filename),
            )
        )

    if not add_elements:
        return AttachmentUploadResult(results=results)

    app_data = _build_draft_application_data(
        to=existing.to,
        cc=existing.cc,
        bcc=existing.bcc,
        subject=existing.subject,
    )
    app_data.append(make_element("AirSyncBase", "Attachments", None, *add_elements))
    change_command = make_element(
        "AirSync",
        "Change",
        None,
        make_element("AirSync", "ServerId", server_id),
        app_data,
    )

    try:
        collection = await _sync_draft_command(
            session, collection_id, change_command, "Draft attachment upload"
        )
        change_resp = collection.find("Responses/Change")
        if change_resp is not None:
            item_status = change_resp.findtext("Status")
            if item_status is not None and item_status != "1":
                raise ActiveSyncError(
                    f"Draft attachment upload failed with item status {item_status}"
                )
            server_id = change_resp.findtext("ServerId") or server_id
    except (ActiveSyncError, httpx.HTTPError) as exc:
        for result_idx, _, _, _ in valid_entries:
            results[result_idx].status = "failed"
            results[result_idx].error = str(exc)
        return AttachmentUploadResult(results=results)

    after_page = await list_attachments(session, f"{collection_id}:{server_id}")
    new_attachments = [
        att for att in after_page.attachments if att.id not in before_ids
    ]
    used_ids: set[str] = set()
    for result_idx, filename, _, _ in valid_entries:
        matched = next(
            (
                att
                for att in new_attachments
                if att.id not in used_ids
                and sanitize_attachment_filename(att.name) == filename
            ),
            None,
        )
        if matched is not None:
            used_ids.add(matched.id)
            results[result_idx].attachment_id = matched.id

    return AttachmentUploadResult(results=results)


async def delete_draft(
    session: ActiveSyncSession, collection_id: str, server_id: str
) -> None:
    delete_command = make_element(
        "AirSync",
        "Delete",
        None,
        make_element("AirSync", "ServerId", server_id),
    )
    collection = await _sync_draft_command(
        session,
        collection_id,
        delete_command,
        "Draft deletion",
        deletes_as_moves=False,
    )
    delete_resp = collection.find("Responses/Delete")
    if delete_resp is not None:
        item_status = delete_resp.findtext("Status")
        if item_status is not None and item_status != "1":
            raise ActiveSyncError(
                f"Draft deletion failed with item status {item_status}"
            )
