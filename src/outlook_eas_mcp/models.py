"""Pydantic models for Microsoft Outlook tools and ActiveSync responses."""

from typing import Literal

from pydantic import BaseModel, ConfigDict, Field


class OutlookBaseModel(BaseModel):
    """Shared base model ignoring unknown API fields."""

    model_config = ConfigDict(extra="ignore", populate_by_name=True)


class OutlookProfile(OutlookBaseModel):
    """Profile of the authenticated Microsoft Graph user."""

    display_name: str = Field(alias="displayName")
    user_principal_name: str = Field(alias="userPrincipalName")


class Recipient(OutlookBaseModel):
    """Parsed email participant."""

    email: str
    name: str | None = None


class MessageBody(OutlookBaseModel):
    """Full email body content and format."""

    format: Literal["text", "html"]
    content: str


class MessageSummary(OutlookBaseModel):
    """Compact email metadata returned by list and search operations."""

    id: str
    folder_id: str | None = None
    subject: str | None = None
    sender: Recipient | None = None
    to: list[Recipient] = Field(default_factory=list)
    received_at: str | None = None
    is_flagged: bool | None = None
    categories: list[str] = Field(default_factory=list)
    is_read: bool | None = None
    is_draft: bool | None = None
    has_attachments: bool | None = None
    preview: str | None = None
    conversation_id: str | None = None


class Message(MessageSummary):
    """Full email message including body and secondary recipients."""

    cc: list[Recipient] = Field(default_factory=list)
    bcc: list[Recipient] = Field(default_factory=list)
    reply_to: list[Recipient] = Field(default_factory=list)
    body: MessageBody | None = None


class MessagePage(OutlookBaseModel):
    """Paginated list or search result page of message summaries."""

    messages: list[MessageSummary] = Field(default_factory=list)
    next_cursor: str | None = None
    total: int | None = None


class MailFolder(OutlookBaseModel):
    """Mail folder metadata from Exchange ActiveSync FolderSync."""

    id: str
    display_name: str
    parent_folder_id: str | None = None
    folder_type: int | None = None


class MailFolderPage(OutlookBaseModel):
    """Collection of mail folders."""

    folders: list[MailFolder] = Field(default_factory=list)


class AttachmentSummary(OutlookBaseModel):
    """Metadata for a single email attachment."""

    id: str
    name: str | None = None
    content_type: str | None = None
    size_bytes: int | None = None
    is_inline: bool | None = None
    content_id: str | None = None
    attachment_type: Literal["file", "item", "reference"] = "file"


class AttachmentPage(OutlookBaseModel):
    """Collection of attachment metadata items for a message."""

    attachments: list[AttachmentSummary] = Field(default_factory=list)


class DownloadedAttachment(OutlookBaseModel):
    """Local file path and metadata for a fetched attachment."""

    file_path: str
    file_uri: str
    name: str
    content_type: str | None = None
    size_bytes: int


class AttachmentFile(OutlookBaseModel):
    """Local file specification for attaching to an Outlook draft."""

    path: str
    name: str | None = None


class AttachmentUploadItem(OutlookBaseModel):
    """Per-file outcome when attaching files to a draft."""

    name: str
    size_bytes: int
    status: Literal["attached", "failed"]
    attachment_id: str | None = None
    error: str | None = None


class AttachmentUploadResult(OutlookBaseModel):
    """Collection of per-file upload outcomes for a draft."""

    results: list[AttachmentUploadItem] = Field(default_factory=list)


class ActionAccepted(OutlookBaseModel):
    """Acknowledgement that Exchange accepted a mailbox action."""

    status: Literal["accepted"] = "accepted"
    message_id: str | None = None
