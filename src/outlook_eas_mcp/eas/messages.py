from __future__ import annotations

import xml.etree.ElementTree as ET
from email.utils import getaddresses
from typing import Literal

from outlook_eas_mcp.models import (
    ActionAccepted,
    Message,
    MessageBody,
    MessagePage,
    MessageSummary,
    Recipient,
)

from .session import ActiveSyncError, ActiveSyncSession, sync_command
from .wbxml import make_element


def _parse_recipients(raw: str | None) -> list[Recipient]:
    if not raw:
        return []
    return [
        Recipient(email=address.strip(), name=name.strip() or None)
        for name, address in getaddresses([raw])
        if address.strip()
    ]


def parse_bool_flag(raw: str | None) -> bool | None:
    if raw is None:
        return None
    return raw == "1"


def _parse_message_fields(
    properties: ET.Element,
    *,
    message_id: str,
    folder_id: str | None,
) -> dict[str, object]:
    sender_list = _parse_recipients(
        properties.findtext("From") or properties.findtext("Sender")
    )
    body_el = properties.find("Body")
    preview = None
    if body_el is not None:
        raw_preview = body_el.findtext("Preview") or body_el.findtext("Data")
        if raw_preview is not None:
            preview = raw_preview.strip()

    return {
        "id": message_id,
        "folder_id": folder_id,
        "subject": properties.findtext("Subject"),
        "sender": sender_list[0] if sender_list else None,
        "to": _parse_recipients(properties.findtext("To")),
        "received_at": properties.findtext("DateReceived"),
        "is_flagged": properties.findtext("Flag/Status") == "2"
        if properties.find("Flag") is not None
        else None,
        "categories": [
            node.text for node in properties.findall("Categories/Category") if node.text
        ],
        "is_read": parse_bool_flag(properties.findtext("Read")),
        "is_draft": parse_bool_flag(properties.findtext("IsDraft")),
        "has_attachments": properties.find("Attachments/Attachment") is not None,
        "preview": preview,
        "conversation_id": properties.findtext("ConversationId"),
    }


def parse_full_message(
    properties: ET.Element,
    *,
    message_id: str,
    folder_id: str | None,
) -> Message:
    fields = _parse_message_fields(
        properties,
        message_id=message_id,
        folder_id=folder_id,
    )

    body: MessageBody | None = None
    body_el = properties.find("Body")
    if body_el is not None:
        data = body_el.findtext("Data")
        if data is not None:
            actual_format: Literal["text", "html"] = (
                "html" if body_el.findtext("Type") == "2" else "text"
            )
            body = MessageBody(format=actual_format, content=data)

    fields.update(
        {
            "cc": _parse_recipients(properties.findtext("Cc")),
            "bcc": _parse_recipients(properties.findtext("Bcc")),
            "reply_to": _parse_recipients(properties.findtext("ReplyTo")),
            "body": body,
        }
    )
    return Message.model_validate(fields)


async def list_messages(
    session: ActiveSyncSession,
    folder_id: str | None = None,
    *,
    top: int = 20,
    next_cursor: str | None = None,
) -> MessagePage:
    """List a page of message summaries from a folder (defaults to Inbox)."""
    if not 1 <= top <= 50:
        raise ValueError("top must be between 1 and 50")

    await session.ensure_provisioned()
    if next_cursor is None:
        collection_id = await session.resolve_folder_id(folder_id, default_type=2)
        sync_key = await session.initial_sync_key(collection_id)
    else:
        collection_id, separator, sync_key = next_cursor.partition(":")
        if not separator or not collection_id or not sync_key:
            raise ValueError("Invalid next_cursor")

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
                make_element("AirSync", "GetChanges"),
                make_element("AirSync", "WindowSize", str(top)),
                make_element(
                    "AirSync",
                    "Options",
                    None,
                    make_element("AirSync", "FilterType", "0"),
                    make_element(
                        "AirSyncBase",
                        "BodyPreference",
                        None,
                        make_element("AirSyncBase", "Type", "1"),
                        make_element("AirSyncBase", "TruncationSize", "0"),
                        make_element("AirSyncBase", "Preview", "255"),
                    ),
                ),
            ),
        ),
    )
    response = await session.post_wbxml("Sync", request)
    if response is None:
        return MessagePage()

    root_status = response.findtext("Status")
    if root_status and root_status != "1":
        raise ActiveSyncError(f"Sync failed with status {root_status}")

    collection = response.find("Collections/Collection")
    if collection is None:
        return MessagePage()

    col_status = collection.findtext("Status")
    if col_status != "1":
        raise ActiveSyncError(
            f"Sync for folder {collection_id} failed with status {col_status}"
        )

    messages: list[MessageSummary] = []
    for add in collection.findall("Commands/Add"):
        server_id = add.findtext("ServerId")
        app_data = add.find("ApplicationData")
        if not server_id or app_data is None:
            continue
        fields = _parse_message_fields(
            app_data,
            message_id=f"{collection_id}:{server_id}",
            folder_id=collection_id,
        )
        messages.append(MessageSummary.model_validate(fields))

    next_sync_key = collection.findtext("SyncKey")
    more_available = collection.find("MoreAvailable") is not None
    cursor = (
        f"{collection_id}:{next_sync_key}" if more_available and next_sync_key else None
    )
    return MessagePage(messages=messages, next_cursor=cursor)


async def list_drafts(
    session: ActiveSyncSession,
    *,
    top: int = 20,
    next_cursor: str | None = None,
) -> MessagePage:
    """List saved drafts from the Drafts folder."""
    page = await list_messages(
        session, folder_id="drafts", top=top, next_cursor=next_cursor
    )
    for message in page.messages:
        if message.is_draft is None:
            message.is_draft = True
    return page


async def search_messages(
    session: ActiveSyncSession,
    query: str,
    *,
    top: int = 20,
    next_cursor: str | None = None,
    folder_id: str | None = None,
) -> MessagePage:
    """Search mailbox messages using Exchange ActiveSync FreeText search."""
    cleaned_query = query.strip()
    if not cleaned_query:
        raise ValueError("query must not be empty")
    if not 1 <= top <= 50:
        raise ValueError("top must be between 1 and 50")

    offset = 0
    if next_cursor is not None:
        try:
            offset = int(next_cursor)
        except ValueError as exc:
            raise ValueError("Invalid next_cursor") from exc
        if offset < 0:
            raise ValueError("Invalid next_cursor")

    await session.ensure_provisioned()
    collection_id = (
        await session.resolve_folder_id(folder_id) if folder_id is not None else None
    )

    and_children: list[ET.Element] = [
        make_element("AirSync", "Class", "Email"),
    ]
    if collection_id is not None:
        and_children.append(make_element("AirSync", "CollectionId", collection_id))
    and_children.append(make_element("Search", "FreeText", cleaned_query))

    option_children: list[ET.Element] = [
        make_element("Search", "Range", f"{offset}-{offset + top - 1}"),
    ]
    if collection_id is None:
        option_children.append(make_element("Search", "DeepTraversal"))
    option_children.append(
        make_element(
            "AirSyncBase",
            "BodyPreference",
            None,
            make_element("AirSyncBase", "Type", "1"),
            make_element("AirSyncBase", "TruncationSize", "0"),
            make_element("AirSyncBase", "Preview", "255"),
        )
    )

    request = make_element(
        "Search",
        "Search",
        None,
        make_element(
            "Search",
            "Store",
            None,
            make_element("Search", "Name", "Mailbox"),
            make_element(
                "Search",
                "Query",
                None,
                make_element("Search", "And", None, *and_children),
            ),
            make_element("Search", "Options", None, *option_children),
        ),
    )
    response = await session.post_wbxml("Search", request)
    if response is None:
        raise ActiveSyncError("Search returned an empty response")

    root_status = response.findtext("Status")
    store_el = response.find("Response/Store")
    store_status = store_el.findtext("Status") if store_el is not None else None
    if root_status != "1" or store_status != "1":
        raise ActiveSyncError(
            f"Search failed with status root={root_status}, store={store_status}"
        )
    assert store_el is not None

    messages: list[MessageSummary] = []
    for result in store_el.findall("Result"):
        long_id = result.findtext("LongId")
        properties = result.find("Properties")
        if not long_id or properties is None:
            continue
        fields = _parse_message_fields(
            properties,
            message_id=long_id,
            folder_id=result.findtext("CollectionId"),
        )
        messages.append(MessageSummary.model_validate(fields))

    raw_total = store_el.findtext("Total")
    total = int(raw_total) if raw_total and raw_total.isdigit() else None
    next_offset = offset + len(messages)
    cursor = (
        str(next_offset)
        if total is not None and next_offset < total and messages
        else None
    )
    return MessagePage(messages=messages, next_cursor=cursor, total=total)


async def fetch_message_properties(
    session: ActiveSyncSession,
    cleaned_id: str,
    *,
    body_format: Literal["text", "html"] = "text",
) -> tuple[ET.Element, str | None]:
    fetch_children: list[ET.Element] = [
        make_element("ItemOperations", "Store", "Mailbox")
    ]

    parsed_collection_id: str | None = None
    if ":" in cleaned_id:
        parsed_collection_id, server_id = cleaned_id.split(":", 1)
        fetch_children.append(
            make_element("AirSync", "CollectionId", parsed_collection_id)
        )
        fetch_children.append(make_element("AirSync", "ServerId", server_id))
    else:
        fetch_children.append(make_element("Search", "LongId", cleaned_id))

    body_type_code = "1" if body_format == "text" else "2"
    fetch_children.append(
        make_element(
            "ItemOperations",
            "Options",
            None,
            make_element(
                "AirSyncBase",
                "BodyPreference",
                None,
                make_element("AirSyncBase", "Type", body_type_code),
            ),
        )
    )

    request = make_element(
        "ItemOperations",
        "ItemOperations",
        None,
        make_element("ItemOperations", "Fetch", None, *fetch_children),
    )
    response = await session.post_wbxml("ItemOperations", request)
    if response is None:
        raise ActiveSyncError("ItemOperations returned an empty response")

    root_status = response.findtext("Status")
    fetch_el = response.find("Response/Fetch")
    fetch_status = fetch_el.findtext("Status") if fetch_el is not None else None
    if root_status != "1" or fetch_el is None or fetch_status != "1":
        raise ActiveSyncError(
            f"Fetch failed for {cleaned_id} (root={root_status}, fetch={fetch_status})"
        )

    properties = fetch_el.find("Properties")
    if properties is None:
        raise ActiveSyncError(f"Fetch response for {cleaned_id} had no Properties")

    folder_id = fetch_el.findtext("CollectionId") or parsed_collection_id
    return properties, folder_id


async def get_message(
    session: ActiveSyncSession,
    message_id: str,
    *,
    body_format: Literal["text", "html"] = "text",
) -> Message:
    """Fetch one full message (including body) by Sync or Search ID."""
    cleaned_id = message_id.strip()
    if not cleaned_id:
        raise ValueError("message_id must not be empty")
    if body_format not in ("text", "html"):
        raise ValueError("body_format must be 'text' or 'html'")

    await session.ensure_provisioned()
    properties, folder_id = await fetch_message_properties(
        session, cleaned_id, body_format=body_format
    )
    return parse_full_message(
        properties,
        message_id=cleaned_id,
        folder_id=folder_id,
    )


def split_sync_id(message_id: str) -> tuple[str, str]:
    folder, _, item = message_id.strip().partition(":")
    if not folder.strip() or not item.strip() or "\x00" in message_id:
        raise ValueError(
            "Use a message ID from outlook_list_messages or outlook_list_drafts"
        )
    return folder, item


async def move_message(
    session: ActiveSyncSession, message_id: str, destination_folder_id: str
) -> ActionAccepted:
    folder, item = split_sync_id(message_id)
    await session.ensure_provisioned()
    destination = await session.resolve_folder_id(destination_folder_id)
    if destination == folder:
        raise ValueError("Message is already in the destination folder")
    request = make_element(
        "Move",
        "MoveItems",
        None,
        make_element(
            "Move",
            "Move",
            None,
            make_element("Move", "SrcMsgId", item),
            make_element("Move", "SrcFldId", folder),
            make_element("Move", "DstFldId", destination),
        ),
    )
    response = await session.post_wbxml("MoveItems", request)
    if response is None:
        raise ActiveSyncError("MoveItems returned an empty response")
    status = response.findtext("Response/Status") or response.findtext("Status")
    if status != "3" or response.findtext("Response/SrcMsgId") != item:
        raise ActiveSyncError(
            f"MoveItems failed or mismatched source ID (status {status})"
        )
    new_id = response.findtext("Response/DstMsgId")
    return ActionAccepted(message_id=f"{destination}:{new_id}" if new_id else None)


async def set_message_flags(
    session: ActiveSyncSession,
    message_id: str,
    *,
    is_read: bool | None = None,
    is_flagged: bool | None = None,
    categories: list[str] | None = None,
) -> ActionAccepted:
    folder, item = split_sync_id(message_id)
    # MS-ASCMD Change guarantees preservation of omitted properties for single-field updates.
    if sum(value is not None for value in (is_read, is_flagged, categories)) != 1:
        raise ValueError("Supply exactly one of is_read, is_flagged, or categories")
    if is_read is not None:
        field = make_element("Email", "Read", "1" if is_read else "0")
    elif is_flagged is not None:
        field = make_element("Email", "Flag")
        if is_flagged:
            field.append(make_element("Email", "Status", "2"))
            field.append(make_element("Email", "FlagType", "Follow up"))
    else:
        assert categories is not None
        field = make_element("Email", "Categories")
        for category in categories:
            if not category.strip() or "\x00" in category:
                raise ValueError("Invalid category name")
            field.append(make_element("Email", "Category", category.strip()))
    await session.ensure_provisioned()
    command = make_element(
        "AirSync",
        "Change",
        None,
        make_element("AirSync", "ServerId", item),
        make_element("AirSync", "ApplicationData", None, field),
    )
    collection = await sync_command(session, folder, command, "Message update")
    change = collection.find("Responses/Change")
    if change is not None and change.findtext("Status") != "1":
        raise ActiveSyncError(
            f"Message update failed with item status {change.findtext('Status')}"
        )
    return ActionAccepted(message_id=message_id.strip())
