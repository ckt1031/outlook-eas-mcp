import re
import urllib.parse

from html2text import HTML2Text
from loguru import logger


def replace_safe_link(match: re.Match[str]) -> str:
    """
    Replace an Outlook Safe Links URL with the original decoded destination URL.

    We intentionally match the *entire* Safe Links URL (including &data=... etc.)
    and then extract the destination from the query string. This prevents partial
    replacement that would leave trailing Safe Links parameters in the text.
    """
    safe_link_full = match.group(0)

    # Safe Links often appears inside HTML attributes, where '&' may be encoded.
    # Normalize before parsing.
    safe_link_for_parse = safe_link_full.replace("&amp;", "&")

    try:
        parsed = urllib.parse.urlsplit(safe_link_for_parse)
        query = urllib.parse.parse_qs(parsed.query)
        # Outlook Safe Links uses `url=...`; some variants use `destination=...`.
        destination = (query.get("url") or query.get("destination") or [None])[0]
        if not destination:
            return safe_link_full

        return urllib.parse.unquote(destination)
    except Exception as e:  # noqa: BLE001
        logger.warning(f"Failed to decode Safe Link: {safe_link_full} ({e})")
        return safe_link_full


def convert_safelinks_from_text(text: str) -> str:
    """
    Match the *entire* Outlook Safe Links URL so replacement doesn't leave
    trailing parameters like "&data=...".

    Example:
    https://apc01.safelinks.protection.outlook.com/?url=<URL>&data=...&sdata=...&reserved=0
    """
    outlook_safe_link_pattern = (
        r"https?://[^\s<>'\")]+safelinks\.protection\.outlook\.com/\?[^\s<>'\")]+"
    )

    # Use re.sub to find all Safe Links and replace them with the decoded URLs.
    match = re.sub(
        outlook_safe_link_pattern, replace_safe_link, text, flags=re.IGNORECASE
    )

    # We might still have safe links in the text, so we need to convert them.
    azure_safe_link_pattern = (
        # Extract the URL from the Safe Link
        # https://nam.safelink.emails.azure.net/?url=<URL>&...
        r"https?:\/\/.*safelink\.emails\.azure\.net\/\\?.*[?&]destination=([^&]*)&"
    )

    match = re.sub(azure_safe_link_pattern, replace_safe_link, match)

    return match


def clean_message_body(content: str | None) -> str:
    if not content:
        return ""

    converter = HTML2Text(bodywidth=0)
    converter.ignore_emphasis = converter.ignore_links = converter.ignore_images = True
    text = converter.handle(convert_safelinks_from_text(content))
    return "\n".join(line for line in text.splitlines() if line.strip()).strip()
