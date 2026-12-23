# outlook-mcp
Outlook MCP client using Exchange ActiveSync API

## Development

Run the CI checks locally with [uv](https://docs.astral.sh/uv/).

```sh
uv sync --locked
uv run --locked ruff check
uv run --locked ruff format --check
uv run --locked ty check
uv run --locked pytest
```

Pytest runs live Outlook tests when `OUTLOOK_MICROSOFT_REFRESH_TOKEN` is set
in the environment or `.env`. Use `uv run --locked pytest --ignore=tests/test_live.py`
to run only offline tests.
