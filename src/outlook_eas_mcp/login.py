import asyncio
from urllib.parse import parse_qsl, urlsplit

import pyperclip
from dotenv import set_key
from loguru import logger

from outlook_eas_mcp.auth import (
    MS_AUTH_SCOPES,
    MS_CLIENT_ID,
    MS_GRAPH_AUTH_SCOPES,
    MS_REDIRECT_URI,
    TOKEN_KEY,
    build_public_client_application,
)
from outlook_eas_mcp.eas.session import ActiveSyncSession
from outlook_eas_mcp.graph import GraphClient


def _read_auth_response_from_clipboard() -> dict[str, str]:
    input("Copy the x-msauth callback URL, then press Enter to continue... ")
    callback_url = pyperclip.paste().strip()
    callback = urlsplit(callback_url)

    if (
        callback.scheme.casefold() != "x-msauth-outlook-prod"
        or callback.netloc.casefold() != "com.microsoft.office.outlook"
    ):
        raise ValueError(
            "Clipboard does not contain the expected x-msauth callback URL"
        )

    auth_response = dict(parse_qsl(callback.query, keep_blank_values=True))
    auth_response.update(parse_qsl(callback.fragment, keep_blank_values=True))
    if "code" not in auth_response and "error" not in auth_response:
        raise ValueError("The callback URL does not contain an authorization response")

    return auth_response


async def _verify_access_tokens(
    graph_access_token: str, activesync_access_token: str
) -> None:
    async with GraphClient(access_token=graph_access_token) as graph_api:
        await graph_api.get_me()

    async with ActiveSyncSession(
        access_token=activesync_access_token
    ) as activesync_api:
        await activesync_api.get_capabilities()


if __name__ == "__main__":
    client = build_public_client_application(client_id=MS_CLIENT_ID)
    flow = client.initiate_auth_code_flow(
        scopes=list(MS_AUTH_SCOPES),
        redirect_uri=MS_REDIRECT_URI,
    )
    if "error" in flow:
        error = flow.get("error_description", flow["error"])
        raise RuntimeError(f"Failed to start sign-in: {error}")

    logger.info(f"Open this URL to sign in:\n{flow['auth_uri']}")
    result = client.acquire_token_by_auth_code_flow(
        flow,
        _read_auth_response_from_clipboard(),
    )

    if "access_token" not in result or "refresh_token" not in result:
        error = result.get("error_description", result.get("error", "Unknown error"))
        raise RuntimeError(f"Failed to acquire tokens: {error}")

    activesync_access_token = result["access_token"]
    refresh_token = result["refresh_token"]

    graph_result = client.acquire_token_by_refresh_token(
        refresh_token=refresh_token,
        scopes=list(MS_GRAPH_AUTH_SCOPES),
    )
    if "access_token" not in graph_result:
        error = graph_result.get(
            "error_description", graph_result.get("error", "Unknown error")
        )
        raise RuntimeError(f"Failed to acquire Microsoft Graph access token: {error}")

    graph_access_token = graph_result["access_token"]
    refresh_token = graph_result.get("refresh_token", refresh_token)

    logger.info("Verifying Graph and ActiveSync access tokens with their APIs...")
    asyncio.run(_verify_access_tokens(graph_access_token, activesync_access_token))

    set_key(".env", TOKEN_KEY, refresh_token)
    logger.success("Saved the verified refresh token to .env")
