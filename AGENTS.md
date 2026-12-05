# AGENTS.md

## Engineering rules
- Do not preserve backward compatibility unless explicitly asked — this is a pre-1.0 beta project, rename/break freely.
- Choose the simplest implementation that fully meets the current requirements. No speculative abstractions, feature flags, or hooks for hypothetical future needs.
- Prefer established, well-maintained libraries over custom implementations (e.g. `exchangelib`, `pydantic`, `mcp` — don't hand-roll what they already solve).
- Fix the root cause, not the symptom. If a bug points at a deeper design issue, say so instead of patching around it.
- Suggest best practices even if they require refactoring — flag them rather than silently working around bad structure.

## Project shape
MCP server exposing on-prem Exchange (EWS) to LLM clients. Source lives under `src/outlook_mcp/`:
- `config.py` — `Settings` (pydantic-settings, reads `.env`, `EXCHANGE_*` / `MCP_*` env vars)
- `auth.py` — NTLM/Basic credential wiring for `exchangelib`
- `exchange_client/` — the Exchange abstraction, split by domain: `base.py` (session/TLS setup, error mapping), `backend.py` (`EWSExchangeBackend`, `build_default_backend`), `email.py`, `calendar.py`, `contacts.py`, `mailbox.py`, `protocol.py` (`ExchangeBackend`: one method per MCP tool, named after it)
- `models.py` — pydantic request/response models for every MCP tool
- `errors.py` — `APIError` and subclasses (`ExchangeUnavailableError`, `AuthFailedError`, ...); `.to_dict()` feeds MCP `isError=true` responses
- `tool_specs.py` — `TOOL_SPECS`, one `ToolSpec` per MCP tool: name, description, request/response model, annotations
- `mcp_tools.py` — `ToolSpec`, `ToolGateway` (queueing, read/write scheduling) and FastMCP binding
- `server.py` — `ToolRegistry` (validates arguments, calls the backend method named after the tool, retries read-only tools while Exchange is busy, maps errors) and the `FastMCP` app entrypoint (`stdio`, or `streamable-http`/`sse` served via uvicorn behind `BearerTokenMiddleware`)
- `smoke.py` — privacy-safe manual smoke check against a real mailbox (`OUTLOOK_MCP_SMOKE_INCLUDE_DATA=true` to see real data)

Package/CLI/repo are all `outlook-ews-mcp` now — `outlook-mcp` was already taken on PyPI, so the PyPI distribution, the two console scripts, and the GitHub repo itself were renamed to match. The Python import path stays `outlook_mcp` (unrenamed, and not worth churning across every file).

## Testing
- Dev deps are an optional extra, not a dependency-group: `uv sync --extra dev` (NOT `uv sync --group dev`, that errors).
- Run tests: `.venv/bin/python -m pytest -q` or `uv run --extra dev pytest -q`. If a bare `pytest` on PATH fails with `ModuleNotFoundError: No module named '_pytest.scope'`, that's a mise-managed global pytest/anyio-plugin mismatch shadowing the project venv — use the venv's pytest directly instead of debugging the global install.
- Tests never hit a real Exchange server: `tests/conftest.py` provides `FakeExchangeBackend` implementing the `ExchangeBackend` protocol. Extend that fake rather than mocking `exchangelib` directly.
- Lint: `.venv/bin/python -m ruff check .` (line length 100, configured in `pyproject.toml`). Format: `.venv/bin/python -m ruff format .`.
- Type check: `.venv/bin/python -m mypy src` (config in `pyproject.toml`; `exchangelib` has no stubs, so it's exempted via `ignore_missing_imports`).
- Coverage gate: `.venv/bin/python -m pytest -q --cov=outlook_mcp`; the floor is `fail_under` in `pyproject.toml` (95%, with coverage at ~99%). New code comes with tests; don't write tests just to hit the number.
- All of the above run in CI: GitHub Actions (`.github/workflows/ci.yml`) and GitLab CI (`.gitlab-ci.yml`, additionally builds the package, runs `pip-audit`, and publishes a Docker image on `main`/tags).

## Conventions
- Errors from `exchange_client/` should surface as `APIError` subclasses so `errors.py` can map them to structured MCP error payloads — don't let raw `exchangelib` exceptions escape the backend.
- `ToolRegistry` talks to the backend only through the `ExchangeBackend` protocol; domain modules (`email.py`, `calendar.py`, `contacts.py`, `mailbox.py`) stay internal to `exchange_client/`.
- Adding a tool: request/response models in `models.py` -> a method named after the tool on `ExchangeBackend` (`protocol.py`) -> its implementation in the domain mixin -> a `ToolSpec` in `tool_specs.py` (`read_only=True` only if it never changes the mailbox or local disk: those are retried and run in parallel) -> the same method on `FakeExchangeBackend` in `tests/conftest.py`. `tests/test_registry.py` fails if a spec has no matching protocol method or request type.
- New Settings fields go in `config.py` with an `EXCHANGE_*`/`MCP_*` alias and must be documented in `README.md`'s env var table and `.env.example`.
