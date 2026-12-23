from typing import Annotated, Literal

from fastmcp import FastMCP
from mcp.types import ToolAnnotations
from pydantic import Field

from outlook_eas_mcp.auth import load_credentials
from outlook_eas_mcp.eas import attachments, drafts, messages, send
from outlook_eas_mcp.eas.session import ActiveSyncSession
from outlook_eas_mcp.graph import GraphClient
from outlook_eas_mcp.models import (
    ActionAccepted,
    AttachmentFile,
    AttachmentPage,
    AttachmentUploadResult,
    DownloadedAttachment,
    MailFolderPage,
    Message,
    MessagePage,
    OutlookProfile,
    Recipient,
)

mcp = FastMCP("Outlook EAS")

_READ_ONLY_ANNOTATIONS = ToolAnnotations(
    read_only_hint=True,
    destructive_hint=False,
    idempotent_hint=True,
    open_world_hint=True,
)
_CREATE_ANNOTATIONS = ToolAnnotations(
    read_only_hint=False,
    destructive_hint=False,
    idempotent_hint=False,
    open_world_hint=True,
)
_SEND_ANNOTATIONS = ToolAnnotations(
    read_only_hint=False,
    destructive_hint=True,
    idempotent_hint=False,
    open_world_hint=True,
)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_get_profile() -> OutlookProfile:
    """Get the authenticated Outlook user's Microsoft Graph profile."""
    async with GraphClient() as api:
        profile = await api.get_me()
    return OutlookProfile.model_validate(profile)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_list_mail_folders(
    parent_folder_id: str | None = None,
    mail_only: bool = True,
) -> MailFolderPage:
    """List Outlook mailbox folders and their IDs.

    Args:
        parent_folder_id: Restrict results to direct children of this folder ID.
        mail_only: Return only mail folders when true; include non-mail folders
            when false.
    """
    async with ActiveSyncSession() as session:
        return await session.list_mail_folders(
            parent_folder_id=parent_folder_id,
            mail_only=mail_only,
        )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_list_messages(
    folder_id: str | None = None,
    top: Annotated[int, Field(ge=1, le=50)] = 20,
    next_cursor: str | None = None,
) -> MessagePage:
    """List a compact page of Outlook message summaries without full bodies.

    Args:
        folder_id: Folder ID from outlook_list_mail_folders or a well-known name
            such as "inbox", "drafts", "sent", "deleted", or "outbox". Defaults
            to Inbox when omitted.
        top: Maximum number of messages to return (1 through 50).
        next_cursor: Pagination cursor returned by a previous page.
    """
    async with ActiveSyncSession() as session:
        return await messages.list_messages(
            session,
            folder_id=folder_id,
            top=top,
            next_cursor=next_cursor,
        )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_list_drafts(
    top: Annotated[int, Field(ge=1, le=50)] = 20,
    next_cursor: str | None = None,
) -> MessagePage:
    """List saved email drafts from the Drafts folder without full bodies.

    Args:
        top: Maximum number of drafts to return (1 through 50).
        next_cursor: Pagination cursor returned by a previous page.
    """
    async with ActiveSyncSession() as session:
        return await messages.list_drafts(session, top=top, next_cursor=next_cursor)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_search_messages(
    query: Annotated[str, Field(min_length=1)],
    folder_id: str | None = None,
    top: Annotated[int, Field(ge=1, le=50)] = 20,
    next_cursor: str | None = None,
) -> MessagePage:
    """Search Outlook messages using Exchange ActiveSync FreeText search.

    Args:
        query: Non-empty search query string.
        folder_id: Optional folder ID or well-known folder name to search within;
            searches the entire mailbox when omitted.
        top: Maximum number of matching messages to return (1 through 50).
        next_cursor: Pagination cursor returned by a previous search page.
    """
    async with ActiveSyncSession() as session:
        return await messages.search_messages(
            session,
            query,
            top=top,
            next_cursor=next_cursor,
            folder_id=folder_id,
        )


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_get_message(
    message_id: Annotated[str, Field(min_length=1)],
    body_format: Literal["text", "html"] = "text",
) -> Message:
    """Fetch one full Outlook message including its body and recipients.

    Args:
        message_id: Exact message ID returned by list, search, or draft tools.
        body_format: Preferred body format ("text" or "html").
    """
    async with ActiveSyncSession() as session:
        return await messages.get_message(session, message_id, body_format=body_format)


@mcp.tool(annotations=_READ_ONLY_ANNOTATIONS)
async def outlook_list_attachments(
    message_id: Annotated[str, Field(min_length=1)],
) -> AttachmentPage:
    """List attachment metadata for an Outlook message without downloading bytes.

    Args:
        message_id: Exact message ID returned by list, search, or draft tools.
    """
    async with ActiveSyncSession() as session:
        return await attachments.list_attachments(session, message_id)


@mcp.tool(annotations=_CREATE_ANNOTATIONS)
async def outlook_fetch_attachment(
    message_id: Annotated[str, Field(min_length=1)],
    attachment_id: Annotated[str, Field(min_length=1)],
) -> DownloadedAttachment:
    """Download a file attachment and save it to a temporary local directory.

    Args:
        message_id: Exact message ID containing the attachment.
        attachment_id: Exact attachment ID returned by outlook_list_attachments.
    """
    async with ActiveSyncSession() as session:
        return await attachments.fetch_attachment(session, message_id, attachment_id)


@mcp.tool(annotations=_CREATE_ANNOTATIONS)
async def outlook_create_draft(
    to: list[Recipient | str] | None = None,
    cc: list[Recipient | str] | None = None,
    bcc: list[Recipient | str] | None = None,
    subject: str = "",
    body: str = "",
    body_format: Literal["text", "html"] = "text",
) -> Message:
    """Create and save a new email draft in the Drafts folder for later review.

    Does not send the message. Use outlook_add_attachments to attach local
    files to the saved draft before sending with outlook_send_draft.
    """
    async with ActiveSyncSession() as session:
        return await drafts.create_draft(
            session,
            to=to,
            cc=cc,
            bcc=bcc,
            subject=subject,
            body=body,
            body_format=body_format,
        )


@mcp.tool(
    annotations=ToolAnnotations(
        read_only_hint=False,
        destructive_hint=True,
        idempotent_hint=True,
        open_world_hint=True,
    )
)
async def outlook_update_draft(
    message_id: Annotated[str, Field(min_length=1)],
    to: list[Recipient | str] | None = None,
    cc: list[Recipient | str] | None = None,
    bcc: list[Recipient | str] | None = None,
    subject: str | None = None,
    body: str | None = None,
    body_format: Literal["text", "html"] | None = None,
) -> Message:
    """Update supplied fields on an existing saved draft in the Drafts folder.

    Omitted fields remain unchanged, while an empty recipient list clears that
    recipient field. Supply at least one mutable field, and specify body_format
    whenever body is provided.
    """
    async with ActiveSyncSession() as session:
        return await drafts.update_draft(
            session,
            message_id,
            to=to,
            cc=cc,
            bcc=bcc,
            subject=subject,
            body=body,
            body_format=body_format,
        )


@mcp.tool(annotations=_CREATE_ANNOTATIONS)
async def outlook_add_attachments(
    message_id: Annotated[str, Field(min_length=1)],
    files: Annotated[list[AttachmentFile | str], Field(min_length=1)],
) -> AttachmentUploadResult:
    """Attach one or more readable local files on the host to a saved draft.

    Each item in files may be a local file path string or an object with
    path and optional display name. Requires a draft message_id in Drafts.
    """
    async with ActiveSyncSession() as session:
        return await drafts.add_attachments(session, message_id, files)


@mcp.tool(annotations=_SEND_ANNOTATIONS)
async def outlook_send_draft(
    message_id: Annotated[str, Field(min_length=1)],
    attachments: list[str] | None = None,
    save_to_sent_items: bool = True,
) -> ActionAccepted:
    """Send an existing saved draft immediately and remove it from Drafts.

    Includes any file attachments already saved on the draft plus optional
    readable local files on the host passed via attachments. A response with
    status="accepted" indicates Exchange accepted the send request, not final
    delivery.
    """
    async with ActiveSyncSession() as session:
        return await send.send_draft(
            session,
            message_id,
            attachments=attachments,
            save_to_sent_items=save_to_sent_items,
        )


@mcp.tool(annotations=_SEND_ANNOTATIONS)
async def outlook_send_email(
    to: Annotated[list[Recipient | str], Field(min_length=1)],
    subject: str,
    body: str,
    cc: list[Recipient | str] | None = None,
    bcc: list[Recipient | str] | None = None,
    body_format: Literal["text", "html"] = "text",
    attachments: list[str] | None = None,
    save_to_sent_items: bool = True,
) -> ActionAccepted:
    """Send a new email immediately without saving a draft first.

    Use outlook_create_draft instead when the user wants to review before
    sending. Optionally attach readable local files on the server host via
    attachments. A response with status="accepted" indicates Exchange accepted
    the send request, not final delivery.
    """
    async with ActiveSyncSession() as session:
        return await send.send_email(
            session,
            to=to,
            subject=subject,
            body=body,
            cc=cc,
            bcc=bcc,
            body_format=body_format,
            attachments=attachments,
            save_to_sent_items=save_to_sent_items,
        )


def main() -> None:

    load_credentials()
    mcp.run(transport="stdio")
