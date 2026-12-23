# outlook-mcp

Use Outlook with MCP via Exchange ActiveSync.

## Sign in

```sh
uv run --locked python -m outlook_eas_mcp.login
```

Sign-in saves your refresh token in the system keyring (Keychain on macOS).
If no keyring is available, it asks before saving the token as plain text in `.env`.

The server looks for the token in this order.

1. `OUTLOOK_MICROSOFT_REFRESH_TOKEN` in the environment
2. System keyring
3. `.env`

## Run checks with [uv](https://docs.astral.sh/uv/)

```sh
uv sync --locked
uv run --locked ruff check
uv run --locked ruff format --check
uv run --locked ty check
uv run --locked pytest
```

Tests use live Outlook data if you set the token in the environment or `.env`.
To skip live tests, run `uv run --locked pytest --ignore=tests/test_live.py`.
