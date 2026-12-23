"""Minimal Microsoft Graph API access."""

import asyncio
from typing import Any, Self

import httpx

from outlook_eas_mcp.auth import (
    MS_GRAPH_AUTH_SCOPES,
    MS_GRAPH_JWT_AUDIENCES,
    RefreshTokenCredential,
)

GRAPH_ME_URL = "https://graph.microsoft.com/v1.0/me"


class GraphClient:
    """Minimal Microsoft Graph API client."""

    def __init__(self, access_token: str | None = None) -> None:
        self.access_token = access_token
        self.credential = (
            RefreshTokenCredential(
                scopes=MS_GRAPH_AUTH_SCOPES,
                audience=MS_GRAPH_JWT_AUDIENCES,
            )
            if access_token is None
            else None
        )
        self.client = httpx.AsyncClient(timeout=30)

    async def __aenter__(self) -> Self:
        return self

    async def __aexit__(self, *_: object) -> None:
        await self.aclose()

    async def aclose(self) -> None:
        await self.client.aclose()

    async def get_me(self) -> dict[str, Any]:
        """Fetch the authenticated user from Microsoft Graph."""
        if self.access_token is not None:
            token = self.access_token
        else:
            assert self.credential is not None
            token = await asyncio.to_thread(self.credential.get_token)
        response = await self.client.get(
            GRAPH_ME_URL,
            headers={"Authorization": f"Bearer {token}"},
        )
        response.raise_for_status()
        return response.json()
