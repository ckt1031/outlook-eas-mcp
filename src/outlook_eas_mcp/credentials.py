import os
from collections.abc import Iterator
from pathlib import Path

import keyring
from dotenv import dotenv_values, set_key
from keyring.backend import KeyringBackend
from keyring.backends.chainer import ChainerBackend
from keyring.errors import NoKeyringError
from loguru import logger

TOKEN_KEY = "OUTLOOK_MICROSOFT_REFRESH_TOKEN"
SERVICE = "outlook-eas-mcp"
ACCOUNT = "refresh_token"

# A chainer may include third-party plaintext stores and write to a
# different backend than the one that returned the credential.
_SYSTEM_BACKENDS = {
    "keyring.backends.macOS",
    "keyring.backends.Windows",
    "keyring.backends.SecretService",
    "keyring.backends.kwallet",
    "keyring.backends.libsecret",
}


def _system_keyrings() -> Iterator[KeyringBackend]:
    backend = keyring.get_keyring()
    candidates = backend.backends if isinstance(backend, ChainerBackend) else [backend]
    for candidate in candidates:
        if type(candidate).__module__ in _SYSTEM_BACKENDS:
            yield candidate


def _write_dotenv(path: Path, token: str) -> None:
    success, _, _ = set_key(path, TOKEN_KEY, token)
    if not success:
        raise OSError("Could not update the refresh token in .env")


def save_login_token(token: str) -> None:
    """Persist a verified interactive login without silently writing plaintext."""
    if os.getenv(TOKEN_KEY):
        logger.warning(
            f"An existing {TOKEN_KEY} will override this login. Unset it to use the saved token."
        )
    for backend in _system_keyrings():
        try:
            backend.set_password(SERVICE, ACCOUNT, token)
        except NoKeyringError:
            continue
        logger.success("Saved the verified refresh token to the system keyring")
        return

    path = Path.cwd() / ".env"
    answer = input(
        f"No system keyring available. Save the refresh token in plaintext to {path}? [y/N] "
    )
    if answer.strip().lower() not in {"y", "yes"}:
        logger.warning("Refresh token was not saved")
        return
    _write_dotenv(path, token)
    logger.success(f"Saved the verified refresh token to {path}")


class RefreshTokenStore:
    """Resolve once so our own environment updates never change the write destination."""

    def __init__(self) -> None:
        self._token: str | None = None
        self._backend: KeyringBackend | None = None
        self._file: Path | None = None

    def load(self) -> str:
        if self._token:
            return self._token
        if token := os.getenv(TOKEN_KEY):
            self._token = token
            return token
        for backend in _system_keyrings():
            try:
                token = backend.get_password(SERVICE, ACCOUNT)
            except NoKeyringError:
                continue
            if token:
                self._backend = backend
                self._token = token
                return token
        path = Path.cwd() / ".env"
        if path.is_file() and (token := dotenv_values(path).get(TOKEN_KEY)):
            self._file = path
            self._token = token
            return token
        raise RuntimeError(
            f"Missing Outlook refresh token. Set {TOKEN_KEY} or run python -m outlook_eas_mcp.login."
        )

    def save(self, token: str) -> None:
        self._token = token
        os.environ[TOKEN_KEY] = token
        try:
            if self._backend is not None:
                self._backend.set_password(SERVICE, ACCOUNT, token)
            elif self._file is not None:
                _write_dotenv(self._file, token)
        except Exception as exc:  # noqa: BLE001
            # Native backends can raise platform-specific exceptions. Never log secrets.
            logger.warning(
                "Could not persist the rotated refresh token ({}). "
                "The new token is available only in this process.",
                type(exc).__name__,
            )
