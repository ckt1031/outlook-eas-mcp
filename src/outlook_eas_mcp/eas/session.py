from __future__ import annotations

import asyncio
import xml.etree.ElementTree as ET
from typing import Self

import httpx

from outlook_eas_mcp.auth import (
    MS_ACTIVESYNC_AUTH_SCOPES,
    MS_ACTIVESYNC_JWT_AUDIENCE,
    RefreshTokenCredential,
    extract_user_from_token,
)
from outlook_eas_mcp.models import MailFolder, MailFolderPage

from .wbxml import decode_wbxml, encode_wbxml, make_element

ACTIVESYNC_URL = "https://outlook.office365.com/Microsoft-Server-ActiveSync"
ACTIVESYNC_PROTOCOL_VERSION = "16.1"
REQUIRED_RESPONSE_HEADERS = ("MS-ASProtocolCommands", "MS-ASProtocolVersions")
WBXML_CONTENT_TYPE = "application/vnd.ms-sync.wbxml"

# [MS-ASCMD] FolderSync Type values representing mail folders.
MAIL_FOLDER_TYPES = frozenset({1, 2, 3, 4, 5, 6, 12})
WELL_KNOWN_FOLDER_TYPES = {
    "inbox": 2,
    "drafts": 3,
    "deleted": 4,
    "deleteditems": 4,
    "deleted items": 4,
    "sent": 5,
    "sentitems": 5,
    "sent items": 5,
    "outbox": 6,
}


class ActiveSyncError(RuntimeError):
    """Raised when an Exchange ActiveSync command returns an error status."""


class ActiveSyncSession:
    """Exchange ActiveSync 16.1 client."""

    def __init__(
        self,
        access_token: str | None = None,
        *,
        # Preserve the existing Exchange device partnership across migration.
        device_id: str = "birdie0001",
    ) -> None:
        self.access_token = access_token
        self.device_id = device_id
        self.credential = (
            RefreshTokenCredential(
                scopes=MS_ACTIVESYNC_AUTH_SCOPES,
                audience=MS_ACTIVESYNC_JWT_AUDIENCE,
            )
            if access_token is None
            else None
        )
        self.client = httpx.AsyncClient(timeout=30)
        self._provisioned = False
        self._policy_key: str | None = None
        self._folder_key: str | None = None
        self._folders: list[MailFolder] | None = None

    async def __aenter__(self) -> Self:
        return self

    async def __aexit__(self, *_: object) -> None:
        await self.aclose()

    async def aclose(self) -> None:
        await self.client.aclose()

    async def get_token(self) -> str:
        if self.access_token is not None:
            return self.access_token
        assert self.credential is not None
        return await asyncio.to_thread(self.credential.get_token)

    async def post_wbxml(self, cmd: str, body: ET.Element) -> ET.Element | None:
        token = await self.get_token()
        params: dict[str, str] = {
            "Cmd": cmd,
            "DeviceId": self.device_id,
            "DeviceType": "Birdie",
        }
        if user := extract_user_from_token(token):
            params["User"] = user

        headers = {
            "Authorization": f"Bearer {token}",
            "MS-ASProtocolVersion": ACTIVESYNC_PROTOCOL_VERSION,
            "Content-Type": WBXML_CONTENT_TYPE,
        }
        if self._policy_key is not None:
            headers["X-MS-PolicyKey"] = self._policy_key

        response = await self.client.post(
            ACTIVESYNC_URL,
            params=params,
            headers=headers,
            content=encode_wbxml(body),
        )
        response.raise_for_status()
        if not response.content:
            return None
        return decode_wbxml(response.content)

    async def ensure_provisioned(self) -> None:
        if self._provisioned:
            return

        # EAS 16.1 requires DeviceInformation in Provision before Sync/Search work.
        request = make_element(
            "Provision",
            "Provision",
            None,
            make_element(
                "Settings",
                "DeviceInformation",
                None,
                make_element(
                    "Settings",
                    "Set",
                    None,
                    make_element("Settings", "Model", "Birdie"),
                    make_element("Settings", "UserAgent", "Birdie/1.0"),
                ),
            ),
            make_element(
                "Provision",
                "Policies",
                None,
                make_element(
                    "Provision",
                    "Policy",
                    None,
                    make_element(
                        "Provision", "PolicyType", "MS-EAS-Provisioning-WBXML"
                    ),
                ),
            ),
        )
        response = await self.post_wbxml("Provision", request)
        if response is None:
            raise ActiveSyncError("Provision returned an empty response")

        status = response.findtext("Status")
        if status != "1":
            raise ActiveSyncError(f"Provision failed with status {status}")

        policy_el = response.find("Policies/Policy")
        if policy_el is not None and policy_el.findtext("Status") == "1":
            policy_key = policy_el.findtext("PolicyKey")
            if policy_key:
                ack = make_element(
                    "Provision",
                    "Provision",
                    None,
                    make_element(
                        "Provision",
                        "Policies",
                        None,
                        make_element(
                            "Provision",
                            "Policy",
                            None,
                            make_element(
                                "Provision", "PolicyType", "MS-EAS-Provisioning-WBXML"
                            ),
                            make_element("Provision", "PolicyKey", policy_key),
                            make_element("Provision", "Status", "1"),
                        ),
                    ),
                )
                self._policy_key = policy_key
                ack_response = await self.post_wbxml("Provision", ack)
                if ack_response is None or ack_response.findtext("Status") != "1":
                    raise ActiveSyncError("Provision policy acknowledgement failed")
                if new_key := ack_response.findtext("Policies/Policy/PolicyKey"):
                    self._policy_key = new_key

        self._provisioned = True

    async def initial_sync_key(self, collection_id: str) -> str:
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
                    make_element("AirSync", "SyncKey", "0"),
                    make_element("AirSync", "CollectionId", collection_id),
                ),
            ),
        )
        response = await self.post_wbxml("Sync", request)
        if response is None:
            raise ActiveSyncError("Initial Sync returned an empty response")

        collection = response.find("Collections/Collection")
        if collection is None:
            raise ActiveSyncError(
                f"Initial Sync failed with status {response.findtext('Status')}"
            )

        status = collection.findtext("Status")
        sync_key = collection.findtext("SyncKey")
        if status != "1" or not sync_key:
            raise ActiveSyncError(
                f"Initial Sync for folder {collection_id} failed with status {status}"
            )
        return sync_key

    async def resolve_folder_id(
        self, folder_id: str | None, *, default_type: int = 2
    ) -> str:
        if folder_id is None:
            target_type: int | None = default_type
        else:
            normalized = folder_id.strip()
            if not normalized:
                raise ValueError("folder_id cannot be blank")
            target_type = WELL_KNOWN_FOLDER_TYPES.get(normalized.casefold())
            if target_type is None:
                return normalized

        if self._folders is None:
            await self.list_mail_folders(mail_only=False)
        assert self._folders is not None
        for folder in self._folders:
            if folder.folder_type == target_type:
                return folder.id
        raise ActiveSyncError(f"Default folder type {target_type} not found")

    async def get_capabilities(self) -> dict[str, str]:
        """Check ActiveSync support using its OPTIONS response headers."""
        token = await self.get_token()
        response = await self.client.options(
            ACTIVESYNC_URL,
            headers={"Authorization": f"Bearer {token}"},
        )
        response.raise_for_status()

        capabilities = {
            name: response.headers.get(name, "").strip()
            for name in REQUIRED_RESPONSE_HEADERS
        }
        missing_headers = [name for name, value in capabilities.items() if not value]
        if missing_headers:
            raise RuntimeError(
                "ActiveSync OPTIONS response is missing required headers: "
                + ", ".join(missing_headers)
            )

        return capabilities

    async def list_mail_folders(
        self,
        parent_folder_id: str | None = None,
        *,
        mail_only: bool = True,
    ) -> MailFolderPage:
        """List folders in the mailbox via FolderSync."""
        await self.ensure_provisioned()
        request = make_element(
            "FolderHierarchy",
            "FolderSync",
            None,
            make_element("FolderHierarchy", "SyncKey", "0"),
        )
        response = await self.post_wbxml("FolderSync", request)
        if response is None:
            raise ActiveSyncError("FolderSync returned an empty response")

        status = response.findtext("Status")
        if status != "1":
            raise ActiveSyncError(f"FolderSync failed with status {status}")

        all_folders: list[MailFolder] = []
        for item in response.findall("Changes/Add"):
            folder_id = item.findtext("ServerId")
            display_name = item.findtext("DisplayName")
            if not folder_id or display_name is None:
                continue
            raw_type = item.findtext("Type")
            folder_type = int(raw_type) if raw_type and raw_type.isdigit() else None
            all_folders.append(
                MailFolder(
                    id=folder_id,
                    display_name=display_name,
                    parent_folder_id=item.findtext("ParentId"),
                    folder_type=folder_type,
                )
            )

        self._folder_key = response.findtext("SyncKey")
        self._folders = all_folders
        folders = all_folders
        if mail_only:
            folders = [f for f in folders if f.folder_type in MAIL_FOLDER_TYPES]
        if parent_folder_id is not None:
            folders = [f for f in folders if f.parent_folder_id == parent_folder_id]

        return MailFolderPage(folders=folders)

    async def save_mail_folder(
        self,
        display_name: str,
        *,
        parent_folder_id: str | None = None,
        folder_id: str | None = None,
    ) -> MailFolder:
        name = display_name.strip()
        if not name or "\0" in name:
            raise ValueError("A valid folder name is required")
        folders = (await self.list_mail_folders()).folders
        if not self._folder_key:
            raise ActiveSyncError("FolderSync returned no SyncKey")
        fields = [make_element("FolderHierarchy", "SyncKey", self._folder_key)]
        if folder_id is None:
            command = "FolderCreate"
            parent = (
                await self.resolve_folder_id(parent_folder_id)
                if parent_folder_id is not None
                else "0"
            )
            if parent != "0" and not any(f.id == parent for f in folders):
                raise ValueError("Unknown mail parent folder")
        else:
            command = "FolderUpdate"
            folder = next((f for f in folders if f.id == folder_id), None)
            if not folder or folder.folder_type != 12 or not folder.parent_folder_id:
                raise ValueError("Only user-created mail folders can be renamed")
            parent = folder.parent_folder_id
            fields.append(make_element("FolderHierarchy", "ServerId", folder_id))
        fields.extend(
            [
                make_element("FolderHierarchy", "ParentId", parent),
                make_element("FolderHierarchy", "DisplayName", name),
            ]
        )
        if folder_id is None:
            fields.append(make_element("FolderHierarchy", "Type", "12"))
        response = await self.post_wbxml(
            command, make_element("FolderHierarchy", command, None, *fields)
        )
        if response is None or response.findtext("Status") != "1":
            status = response.findtext("Status") if response is not None else None
            raise ActiveSyncError(f"{command} failed with status {status}")
        self._folders = None
        result_id = folder_id or response.findtext("ServerId")
        if not result_id:
            raise ActiveSyncError("FolderCreate returned no ServerId")
        return MailFolder(
            id=result_id, display_name=name, parent_folder_id=parent, folder_type=12
        )


async def sync_command(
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
