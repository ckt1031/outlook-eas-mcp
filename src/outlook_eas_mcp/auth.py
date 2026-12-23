import time
from threading import Lock
from typing import ClassVar

import jwt
import requests
from msal import PublicClientApplication
from requests.adapters import HTTPAdapter

from outlook_eas_mcp.credentials import RefreshTokenStore

_token_store = RefreshTokenStore()


# App name: Outlook Mobile
MS_CLIENT_ID = "27922004-5251-4030-b22d-91ecd9a37ea4"
MS_GRAPH_AUTH_SCOPES = ("00000003-0000-0000-c000-000000000000/.default",)
MS_ACTIVESYNC_AUTH_SCOPES = ("https://outlook.office365.com//.default",)
MS_AUTH_SCOPES = (*MS_ACTIVESYNC_AUTH_SCOPES, "email")
MS_GRAPH_JWT_AUDIENCES = (
    "00000003-0000-0000-c000-000000000000",
    "00000003-0000-0000-c000-000000000000/",
    "https://graph.microsoft.com",
    "https://graph.microsoft.com/",
)
MS_ACTIVESYNC_JWT_AUDIENCE = "https://outlook.office365.com/"
MS_REDIRECT_URI = "x-msauth-outlook-prod://com.microsoft.Office.Outlook"


def build_public_client_application(*, client_id: str) -> PublicClientApplication:
    session = requests.Session()
    # MSAL will use this session for all HTTP requests
    session.trust_env = True

    adapter = HTTPAdapter(max_retries=1)
    session.mount("http://", adapter)
    session.mount("https://", adapter)

    return PublicClientApplication(
        client_id=client_id,
        authority="https://login.microsoftonline.com/common",
        http_client=session,
    )


def _verify_access_token_audience(
    access_token: str, audience: str | tuple[str, ...]
) -> None:
    try:
        # Verification of signature is not needed here, since we only care about the audience claim.
        # The token is verified by Microsoft when it is used to access the API.
        jwt.decode(
            access_token,
            audience=audience,
            options={"verify_signature": False, "verify_aud": True},
        )
    except jwt.PyJWTError as exc:
        raise RuntimeError(
            "Microsoft returned an access token for an unexpected audience"
        ) from exc


class RefreshTokenCredential:
    # Separate resource scopes need separate cached access tokens.
    _access_tokens: ClassVar[dict[tuple[str, ...], tuple[str, float]]] = {}
    _token_lock: ClassVar[Lock] = Lock()

    def __init__(
        self,
        *,
        scopes: tuple[str, ...] = MS_ACTIVESYNC_AUTH_SCOPES,
        audience: str | tuple[str, ...] = MS_ACTIVESYNC_JWT_AUDIENCE,
    ) -> None:
        self.scopes = scopes
        self.audience = audience
        self.app = build_public_client_application(client_id=MS_CLIENT_ID)

    def get_token(self) -> str:
        cls = type(self)
        with cls._token_lock:
            cached_token = cls._access_tokens.get(self.scopes)
            if cached_token and time.time() < cached_token[1]:
                return cached_token[0]

            refresh_token = _token_store.load()
            result = self.app.acquire_token_by_refresh_token(
                refresh_token=refresh_token,
                scopes=list(self.scopes),
            )

            if "access_token" not in result:
                raise RuntimeError(
                    f"Failed to acquire token: {result.get('error', 'Unknown error')}"
                )

            # Update refresh token
            if new_refresh_token := result.get("refresh_token"):
                _token_store.save(new_refresh_token)

            access_token = result["access_token"]
            _verify_access_token_audience(access_token, self.audience)

            expires_in = int(result.get("expires_in", 3600))
            cls._access_tokens[self.scopes] = (
                access_token,
                time.time() + max(expires_in - 60, 0),
            )

            return access_token


def extract_user_from_token(token: str) -> str | None:
    try:
        claims = jwt.decode(token, options={"verify_signature": False})
    except jwt.PyJWTError:
        return None
    for key in ("upn", "unique_name", "preferred_username", "email"):
        value = claims.get(key)
        if isinstance(value, str) and value:
            return value
    return None
