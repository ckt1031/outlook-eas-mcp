"""Live, read-only checks for the Outlook APIs."""

import os

import pytest
from dotenv import load_dotenv

from outlook_eas_mcp.eas import messages
from outlook_eas_mcp.eas.session import ActiveSyncSession
from outlook_eas_mcp.graph import GraphClient
from outlook_eas_mcp.models import MailFolderPage, Message, MessagePage

load_dotenv()

HAS_OUTLOOK_REFRESH_TOKEN = bool(os.getenv("OUTLOOK_MICROSOFT_REFRESH_TOKEN"))
SKIP_REASON = "Missing Outlook Microsoft refresh token"


@pytest.mark.asyncio
@pytest.mark.skipif(not HAS_OUTLOOK_REFRESH_TOKEN, reason=SKIP_REASON)
async def test_graph_me() -> None:
    async with GraphClient() as api:
        profile = await api.get_me()

    assert profile.get("id")


@pytest.mark.asyncio
@pytest.mark.skipif(not HAS_OUTLOOK_REFRESH_TOKEN, reason=SKIP_REASON)
async def test_activesync_capabilities() -> None:
    async with ActiveSyncSession() as api:
        capabilities = await api.get_capabilities()

    assert capabilities["MS-ASProtocolCommands"]
    assert capabilities["MS-ASProtocolVersions"]


@pytest.mark.asyncio
@pytest.mark.skipif(not HAS_OUTLOOK_REFRESH_TOKEN, reason=SKIP_REASON)
async def test_activesync_list_mail_folders() -> None:
    async with ActiveSyncSession() as api:
        page = await api.list_mail_folders()

    assert isinstance(page, MailFolderPage)
    assert page.folders
    folder_types = {folder.folder_type for folder in page.folders}
    assert 2 in folder_types  # Inbox
    assert 3 in folder_types  # Drafts


@pytest.mark.asyncio
@pytest.mark.skipif(not HAS_OUTLOOK_REFRESH_TOKEN, reason=SKIP_REASON)
async def test_activesync_list_messages() -> None:
    async with ActiveSyncSession() as api:
        page1 = await messages.list_messages(api, top=2)
        assert isinstance(page1, MessagePage)
        assert page1.messages
        assert all(":" in msg.id for msg in page1.messages)

        if page1.next_cursor:
            page2 = await messages.list_messages(
                api, top=2, next_cursor=page1.next_cursor
            )
            assert page2.messages
            assert {m.id for m in page1.messages}.isdisjoint(
                {m.id for m in page2.messages}
            )


@pytest.mark.asyncio
@pytest.mark.skipif(not HAS_OUTLOOK_REFRESH_TOKEN, reason=SKIP_REASON)
async def test_activesync_search_and_get_message() -> None:
    async with ActiveSyncSession() as api:
        inbox_page = await messages.list_messages(api, top=1)
        assert inbox_page.messages
        first_msg = inbox_page.messages[0]

        # Verify get_message works for Sync IDs (CollectionId:ServerId) in text and html.
        full_text = await messages.get_message(api, first_msg.id, body_format="text")
        full_html = await messages.get_message(api, first_msg.id, body_format="html")
        assert isinstance(full_text, Message)
        assert full_text.id == first_msg.id
        assert full_text.body is not None
        assert full_text.body.format == "text"
        assert full_html.body is not None
        assert full_html.body.format == "html"

        # Derive a query token from an existing subject so the test stays account-agnostic.
        words = [w for w in (first_msg.subject or "").split() if len(w) >= 4]
        query = words[0] if words else "email"
        search_page = await messages.search_messages(api, query, top=2)
        assert isinstance(search_page, MessagePage)
        assert search_page.messages

        # Verify get_message also works for Search LongIds.
        searched_full = await messages.get_message(api, search_page.messages[0].id)
        assert searched_full.body is not None

        empty_page = await messages.search_messages(
            api, "zzzxxyy999111nevermatch", top=2
        )
        assert empty_page.messages == []


@pytest.mark.asyncio
@pytest.mark.skipif(not HAS_OUTLOOK_REFRESH_TOKEN, reason=SKIP_REASON)
async def test_activesync_list_drafts() -> None:
    async with ActiveSyncSession() as api:
        page = await messages.list_drafts(api, top=5)

    assert isinstance(page, MessagePage)
    assert all(msg.is_draft is True for msg in page.messages)
