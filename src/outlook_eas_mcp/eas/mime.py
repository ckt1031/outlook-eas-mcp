from __future__ import annotations

import mimetypes
from collections.abc import Sequence
from dataclasses import dataclass
from datetime import UTC, datetime
from email.message import EmailMessage
from email.policy import SMTP
from email.utils import format_datetime, formataddr, make_msgid
from pathlib import Path
from typing import Literal

from outlook_eas_mcp.models import Recipient

DEFAULT_MAX_ATTACHMENT_BYTES = 25 * 1024 * 1024


def format_recipients(recipients: Sequence[Recipient | str]) -> str:
    formatted: list[str] = []
    for item in recipients:
        if isinstance(item, Recipient):
            email = item.email.strip()
            if not email:
                raise ValueError("Recipient email must not be empty")
            name = item.name.strip() if item.name else None
            formatted.append(formataddr((name, email)))
        else:
            cleaned = item.strip()
            if not cleaned:
                raise ValueError("Recipient email must not be empty")
            formatted.append(cleaned)
    return ", ".join(formatted)


def sanitize_attachment_filename(name: str | None) -> str:
    if not name:
        return "attachment.bin"
    # Strip both POSIX and Windows directory components so email filenames stay local.
    basename = name.replace("\\", "/").rsplit("/", 1)[-1]
    cleaned = "".join(ch for ch in basename if ord(ch) >= 32 and ch != "\x7f").strip()
    if not cleaned or cleaned in {".", ".."}:
        return "attachment.bin"
    return cleaned


def guess_mime_parts(
    filename: str, explicit_type: str | None = None
) -> tuple[str, str]:
    mime_type = (
        explicit_type or mimetypes.guess_type(filename)[0] or "application/octet-stream"
    )
    maintype, _, subtype = mime_type.partition("/")
    return maintype or "application", subtype or "octet-stream"


@dataclass(frozen=True, slots=True)
class MimeAttachment:
    filename: str
    maintype: str
    subtype: str
    data: bytes
    is_inline: bool = False
    content_id: str | None = None


def format_content_id(content_id: str | None) -> str | None:
    if not content_id:
        return None
    cleaned = content_id.strip().strip("<>").strip()
    return f"<{cleaned}>" if cleaned else None


def read_local_attachment(
    file_path: str | Path,
    *,
    display_name: str | None = None,
    max_bytes: int = DEFAULT_MAX_ATTACHMENT_BYTES,
) -> MimeAttachment:
    raw_path = str(file_path).strip()
    if not raw_path:
        raise ValueError("Attachment path must not be empty")
    path = Path(raw_path).expanduser()
    if not path.is_file():
        raise FileNotFoundError(f"Attachment file not found: {path}")

    size = path.stat().st_size
    if size > max_bytes:
        raise ValueError(
            f"Attachment {path.name!r} ({size} bytes) exceeds limit ({max_bytes} bytes)"
        )

    data = path.read_bytes()
    resolved_name = (
        sanitize_attachment_filename(display_name)
        if display_name is not None
        else path.name
    )
    maintype, subtype = guess_mime_parts(resolved_name)
    return MimeAttachment(
        filename=resolved_name,
        maintype=maintype,
        subtype=subtype,
        data=data,
    )


def build_mime_message(
    *,
    sender: str | None,
    to: Sequence[Recipient | str] | None = None,
    cc: Sequence[Recipient | str] | None = None,
    bcc: Sequence[Recipient | str] | None = None,
    reply_to: Sequence[Recipient | str] | None = None,
    subject: str = "",
    body: str = "",
    body_format: Literal["text", "html"] = "text",
    attachments: Sequence[str | Path] | None = None,
    preloaded_attachments: Sequence[MimeAttachment] | None = None,
) -> str:
    if body_format not in ("text", "html"):
        raise ValueError("body_format must be 'text' or 'html'")

    formatted_to = format_recipients(to) if to else ""
    formatted_cc = format_recipients(cc) if cc else ""
    formatted_bcc = format_recipients(bcc) if bcc else ""
    if not (formatted_to or formatted_cc or formatted_bcc):
        raise ValueError("At least one recipient is required")

    loaded_attachments = list(preloaded_attachments or ())
    loaded_attachments.extend(
        read_local_attachment(file_path) for file_path in (attachments or ())
    )
    total_attachment_bytes = sum(len(item.data) for item in loaded_attachments)
    if total_attachment_bytes > DEFAULT_MAX_ATTACHMENT_BYTES:
        raise ValueError(
            f"Total attachment size ({total_attachment_bytes} bytes) "
            f"exceeds limit ({DEFAULT_MAX_ATTACHMENT_BYTES} bytes)"
        )

    message = EmailMessage(policy=SMTP)
    if sender:
        message["From"] = sender
    if formatted_to:
        message["To"] = formatted_to
    if formatted_cc:
        message["Cc"] = formatted_cc
    if formatted_bcc:
        message["Bcc"] = formatted_bcc
    if reply_to:
        formatted_reply_to = format_recipients(reply_to)
        if formatted_reply_to:
            message["Reply-To"] = formatted_reply_to
    message["Subject"] = subject
    message["Date"] = format_datetime(datetime.now(UTC))
    message["Message-ID"] = make_msgid()

    subtype = "html" if body_format == "html" else "plain"
    message.set_content(body, subtype=subtype, charset="utf-8")

    # Related inline parts must precede regular attachments because EmailMessage
    # cannot convert an existing multipart/mixed container to multipart/related.
    for item in loaded_attachments:
        if item.is_inline:
            message.add_related(
                item.data,
                maintype=item.maintype,
                subtype=item.subtype,
                filename=item.filename,
                disposition="inline",
                cid=format_content_id(item.content_id),
            )
    for item in loaded_attachments:
        if not item.is_inline:
            message.add_attachment(
                item.data,
                maintype=item.maintype,
                subtype=item.subtype,
                filename=item.filename,
                cid=format_content_id(item.content_id),
            )
    return message.as_string()
