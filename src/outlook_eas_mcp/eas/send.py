from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Sequence
from pathlib import Path
from typing import Literal
from uuid import uuid4

from outlook_eas_mcp.auth import extract_user_from_token
from outlook_eas_mcp.models import ActionAccepted, Recipient

from .attachments import fetch_attachment_bytes, parse_attachments
from .drafts import delete_draft, resolve_draft_target
from .messages import (
    fetch_message_properties,
    get_message,
    parse_full_message,
    split_sync_id,
)
from .mime import (
    MimeAttachment,
    build_mime_message,
    format_content_id,
    format_recipients,
    guess_mime_parts,
    sanitize_attachment_filename,
)
from .session import ActiveSyncError, ActiveSyncSession
from .wbxml import make_element


async def _send_mime(
    session: ActiveSyncSession,
    mime_text: str,
    *,
    command: Literal["SendMail", "SmartReply", "SmartForward"] = "SendMail",
    source_id: str | None = None,
    save_to_sent_items: bool = True,
) -> None:
    await session.ensure_provisioned()
    children: list[ET.Element] = [
        make_element("ComposeMail", "ClientId", uuid4().hex),
    ]
    if save_to_sent_items:
        children.append(make_element("ComposeMail", "SaveInSentItems"))
    if source_id is not None:
        source = make_element("ComposeMail", "Source")
        if ":" in source_id:
            folder, item = split_sync_id(source_id)
            source.append(make_element("ComposeMail", "FolderId", folder))
            source.append(make_element("ComposeMail", "ItemId", item))
        else:
            source.append(make_element("ComposeMail", "LongId", source_id))
        children.append(source)
    children.append(make_element("ComposeMail", "Mime", mime_text))
    request = make_element("ComposeMail", command, None, *children)

    # Exchange returns an empty HTTP 200 body on successful submission; do not retry.
    response = await session.post_wbxml(command, request)
    if response is not None:
        status = response.findtext("Status")
        if status != "1":
            raise ActiveSyncError(f"{command} failed with status {status}")


async def send_email(
    session: ActiveSyncSession,
    *,
    to: Sequence[Recipient | str],
    subject: str,
    body: str,
    cc: Sequence[Recipient | str] | None = None,
    bcc: Sequence[Recipient | str] | None = None,
    body_format: Literal["text", "html"] = "text",
    attachments: Sequence[str | Path] | None = None,
    save_to_sent_items: bool = True,
) -> ActionAccepted:
    """Send a new email message immediately via Exchange ActiveSync SendMail."""
    if body_format not in ("text", "html"):
        raise ValueError("body_format must be 'text' or 'html'")
    if not format_recipients(to):
        raise ValueError("At least one 'to' recipient is required")
    if cc is not None:
        format_recipients(cc)
    if bcc is not None:
        format_recipients(bcc)

    token = await session.get_token()
    mime_text = build_mime_message(
        sender=extract_user_from_token(token),
        to=to,
        cc=cc,
        bcc=bcc,
        subject=subject,
        body=body,
        body_format=body_format,
        attachments=attachments,
    )
    await _send_mime(session, mime_text, save_to_sent_items=save_to_sent_items)
    return ActionAccepted(status="accepted")


async def send_draft(
    session: ActiveSyncSession,
    message_id: str,
    *,
    attachments: Sequence[str | Path] | None = None,
    save_to_sent_items: bool = True,
) -> ActionAccepted:
    """Send an existing saved draft and remove it from the Drafts folder."""
    cleaned_id, collection_id, server_id = await resolve_draft_target(
        session, message_id
    )

    properties, folder_id = await fetch_message_properties(
        session, cleaned_id, body_format="text"
    )
    if properties.findtext("NativeBodyType") == "2":
        properties, folder_id = await fetch_message_properties(
            session, cleaned_id, body_format="html"
        )

    draft = parse_full_message(
        properties,
        message_id=cleaned_id,
        folder_id=folder_id,
    )
    if draft.is_draft is False:
        raise ActiveSyncError(f"Message {cleaned_id} is not a draft")
    if not (draft.to or draft.cc or draft.bcc):
        raise ValueError("Draft must have at least one recipient before sending")

    existing_attachments: list[MimeAttachment] = []
    for att in parse_attachments(properties):
        if att.attachment_type != "file":
            raise ActiveSyncError(
                f"Sending drafts with {att.attachment_type} attachments is not supported"
            )
        data, fetched_type = await fetch_attachment_bytes(session, att.id)
        safe_name = sanitize_attachment_filename(att.name)
        maintype, subtype = guess_mime_parts(
            safe_name, fetched_type or att.content_type
        )
        formatted_cid = format_content_id(att.content_id)
        is_inline = bool(att.is_inline) or (
            att.is_inline is None and formatted_cid is not None
        )
        existing_attachments.append(
            MimeAttachment(
                filename=safe_name,
                maintype=maintype,
                subtype=subtype,
                data=data,
                is_inline=is_inline,
                content_id=formatted_cid,
            )
        )

    token = await session.get_token()
    body_content = draft.body.content if draft.body is not None else ""
    body_format: Literal["text", "html"] = (
        draft.body.format if draft.body is not None else "text"
    )
    mime_text = build_mime_message(
        sender=extract_user_from_token(token),
        to=draft.to,
        cc=draft.cc,
        bcc=draft.bcc,
        reply_to=draft.reply_to,
        subject=draft.subject or "",
        body=body_content,
        body_format=body_format,
        attachments=attachments,
        preloaded_attachments=existing_attachments,
    )
    await _send_mime(session, mime_text, save_to_sent_items=save_to_sent_items)

    try:
        await delete_draft(session, collection_id, server_id)
    except Exception as exc:
        raise ActiveSyncError(
            f"Draft {cleaned_id} was accepted for sending, "
            f"but removing it from Drafts failed: {exc}"
        ) from exc

    return ActionAccepted(status="accepted", message_id=cleaned_id)


async def respond_to_message(
    session: ActiveSyncSession,
    message_id: str,
    body: str,
    *,
    action: Literal["reply", "reply_all", "forward"],
    to: Sequence[Recipient | str] | None = None,
    body_format: Literal["text", "html"] = "text",
    save_to_sent_items: bool = True,
) -> ActionAccepted:
    if action == "forward":
        if not to or not format_recipients(to):
            raise ValueError("Forward requires a recipient")
    elif to is not None:
        raise ValueError("Reply recipients come from the original message")
    original = await get_message(session, message_id)
    if original.is_draft:
        raise ValueError("Cannot reply to or forward a draft")
    sender = extract_user_from_token(await session.get_token())
    cc: list[Recipient] = []
    if action != "forward":
        targets = original.reply_to or ([original.sender] if original.sender else [])
        if not targets:
            raise ValueError("Original message has no reply address")
        to = targets
        if action == "reply_all":
            if not sender:
                raise ValueError("Cannot identify mailbox address for reply-all")
            seen = {sender.casefold()}
            recipients: list[Recipient] = []
            for address in [*targets, *original.to, *original.cc]:
                key = address.email.casefold()
                if key not in seen:
                    seen.add(key)
                    recipients.append(address)
            if not recipients:
                raise ValueError("No other recipients for reply-all")
            to, cc = recipients[:1], recipients[1:]
    prefix = "FW:" if action == "forward" else "RE:"
    subject = original.subject or ""
    if not subject.upper().startswith(prefix):
        subject = f"{prefix} {subject}"
    mime = build_mime_message(
        sender=sender, to=to, cc=cc, subject=subject, body=body, body_format=body_format
    )
    await _send_mime(
        session,
        mime,
        command="SmartForward" if action == "forward" else "SmartReply",
        source_id=original.id,
        save_to_sent_items=save_to_sent_items,
    )
    return ActionAccepted()
