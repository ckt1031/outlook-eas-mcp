import os
from pathlib import Path
from unittest.mock import Mock, call

import pytest
from dotenv import dotenv_values
from keyring.errors import KeyringLocked, NoKeyringError, PasswordSetError

from outlook_eas_mcp import auth, credentials
from outlook_eas_mcp.credentials import (
    ACCOUNT,
    SERVICE,
    TOKEN_KEY,
    RefreshTokenStore,
    save_login_token,
)


@pytest.fixture
def backend(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> Mock:
    monkeypatch.chdir(tmp_path)
    # Ensure pytest also restores direct os.environ writes on rotation.
    monkeypatch.setenv(TOKEN_KEY, "")
    monkeypatch.delenv(TOKEN_KEY)
    fake = Mock()
    fake.get_password.return_value = None
    monkeypatch.setattr(credentials, "_system_keyrings", lambda: iter([fake]))
    return fake


def test_environment_override(backend: Mock, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(TOKEN_KEY, "injected")
    store = RefreshTokenStore()
    assert store.load() == "injected"
    store.save("new")
    assert os.environ[TOKEN_KEY] == "new"
    assert not backend.mock_calls
    assert not Path(".env").exists()


def test_shared_rotation(backend: Mock, monkeypatch: pytest.MonkeyPatch) -> None:
    backend.get_password.return_value = "first"
    Path(".env").write_text(f"{TOKEN_KEY}=fallback\n")
    client = Mock()
    client.acquire_token_by_refresh_token.side_effect = [
        {"access_token": "graph", "refresh_token": "second"},
        {"access_token": "eas", "refresh_token": "third"},
    ]
    monkeypatch.setattr(auth, "_token_store", RefreshTokenStore())
    monkeypatch.setattr(auth.RefreshTokenCredential, "_access_tokens", {})
    monkeypatch.setattr(
        auth, "build_public_client_application", Mock(return_value=client)
    )
    monkeypatch.setattr(auth, "_verify_access_token_audience", Mock())
    assert (
        auth.RefreshTokenCredential(scopes=auth.MS_GRAPH_AUTH_SCOPES).get_token()
        == "graph"
    )
    assert auth.RefreshTokenCredential().get_token() == "eas"
    backend.get_password.assert_called_once_with(SERVICE, ACCOUNT)
    assert (
        client.acquire_token_by_refresh_token.call_args.kwargs["refresh_token"]
        == "second"
    )
    assert backend.set_password.call_args_list == [
        call(SERVICE, ACCOUNT, "second"),
        call(SERVICE, ACCOUNT, "third"),
    ]
    assert os.environ[TOKEN_KEY] == "third"
    assert dotenv_values(".env")[TOKEN_KEY] == "fallback"


@pytest.mark.parametrize("error", [None, NoKeyringError()])
def test_dotenv_rotation(backend: Mock, error: Exception | None) -> None:
    backend.get_password.side_effect = error
    Path(".env").write_text(f"{TOKEN_KEY}=local\nOTHER=keep\n")
    store = RefreshTokenStore()
    assert store.load() == "local"
    store.save("updated")
    assert os.environ[TOKEN_KEY] == "updated"
    assert dotenv_values(".env") == {TOKEN_KEY: "updated", "OTHER": "keep"}
    backend.set_password.assert_not_called()


def test_locked_keyring(backend: Mock) -> None:
    Path(".env").write_text(f"{TOKEN_KEY}=local\n")
    backend.get_password.side_effect = KeyringLocked()
    backend.set_password.side_effect = KeyringLocked()
    with pytest.raises(KeyringLocked):
        RefreshTokenStore().load()
    with pytest.raises(KeyringLocked):
        save_login_token("new")
    assert dotenv_values(".env")[TOKEN_KEY] == "local"


def test_rotation_failure(backend: Mock, monkeypatch: pytest.MonkeyPatch) -> None:
    warning = Mock()
    monkeypatch.setattr(credentials.logger, "warning", warning)
    backend.get_password.return_value = "old"
    backend.set_password.side_effect = PasswordSetError("sensitive")
    store = RefreshTokenStore()
    assert store.load() == "old"
    store.save("rotated-secret")
    assert store.load() == os.environ[TOKEN_KEY] == "rotated-secret"
    warning.assert_called_once()
    assert "sensitive" not in str(warning.call_args)
    assert "rotated-secret" not in str(warning.call_args)
    assert not Path(".env").exists()


def test_keyring_login(backend: Mock) -> None:
    save_login_token("verified")
    backend.set_password.assert_called_once_with(SERVICE, ACCOUNT, "verified")
    assert not Path(".env").exists()


@pytest.mark.parametrize("answer", ["", "y"])
def test_login_fallback(
    backend: Mock, monkeypatch: pytest.MonkeyPatch, answer: str
) -> None:
    backend.set_password.side_effect = NoKeyringError()
    monkeypatch.setattr("builtins.input", lambda _: answer)
    save_login_token("verified")
    if answer:
        assert dotenv_values(".env")[TOKEN_KEY] == "verified"
    else:
        assert not Path(".env").exists()


def test_unsupported_backend(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.chdir(tmp_path)
    monkeypatch.delenv(TOKEN_KEY, raising=False)
    unsupported = Mock()
    monkeypatch.setattr(credentials.keyring, "get_keyring", lambda: unsupported)
    with pytest.raises(RuntimeError, match="outlook_eas_mcp.login"):
        RefreshTokenStore().load()
    assert not unsupported.mock_calls


def test_native_chain_rotation(monkeypatch: pytest.MonkeyPatch) -> None:
    class Native:
        __module__ = "keyring.backends.macOS"

        def __init__(self, token: str | None) -> None:
            self.get_password = Mock(return_value=token)
            self.set_password = Mock()

    monkeypatch.setenv(TOKEN_KEY, "")
    first, second = Native(None), Native("stored")
    third_party = Mock()
    chain = Mock(spec=credentials.ChainerBackend)
    chain.backends = [third_party, first, second]
    monkeypatch.setattr(credentials.keyring, "get_keyring", lambda: chain)
    store = RefreshTokenStore()
    assert store.load() == "stored"
    store.save("new")
    assert not third_party.mock_calls
    first.set_password.assert_not_called()
    second.set_password.assert_called_once_with(SERVICE, ACCOUNT, "new")
