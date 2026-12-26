from __future__ import annotations

import logging
import secrets
import sys
import time
import traceback
from collections.abc import Callable
from logging.handlers import RotatingFileHandler
from typing import Any

import uvicorn
from pydantic import TypeAdapter
from starlette.responses import PlainTextResponse

from . import __version__, telemetry
from .config import Settings, get_settings
from .errors import APIError, normalize_exception
from .exchange_client import ExchangeClient, build_default_backend
from .mcp_tools import ToolGateway, register_mcp_tools
from .models import dump_model
from .tool_specs import TOOL_SPECS

logger = logging.getLogger(__name__)


def configure_logging(settings: Settings) -> None:
    handlers: list[logging.Handler]
    if settings.log_file is not None:
        handlers = [
            RotatingFileHandler(settings.log_file, maxBytes=10 * 1024 * 1024, backupCount=3)
        ]
    else:
        handlers = [logging.StreamHandler(sys.stderr)]
    # LOG_LEVEL only applies to our own loggers. The root level stays at the
    # logging-module default (WARNING) so third-party libraries -- notably
    # exchangelib -- don't get promoted to DEBUG just because an operator
    # wants verbose outlook_mcp logs.
    logging.basicConfig(
        format="%(asctime)s %(levelname)s %(name)s %(message)s",
        handlers=handlers,
    )
    logging.getLogger("outlook_mcp").setLevel(getattr(logging, settings.log_level))
    # exchangelib.util logs full SOAP request/response XML -- message bodies,
    # recipients, base64 attachment contents -- at DEBUG, and also embeds that
    # same XML in a log.error() call whenever an unexpected transport exception
    # is raised. That error call fires regardless of the configured level, so
    # these loggers are always pinned to CRITICAL rather than left to inherit
    # whatever level the operator picks for LOG_LEVEL.
    logging.getLogger("exchangelib.util").setLevel(logging.CRITICAL)
    logging.getLogger("exchangelib.util.xml").setLevel(logging.CRITICAL)


class BearerTokenMiddleware:
    """Raw ASGI middleware gating every HTTP request behind a static bearer token.

    Deliberately not Starlette's BaseHTTPMiddleware: that buffers the whole
    response, which breaks the long-lived event streams both HTTP transports
    use. Lifespan scopes pass through, so the streamable-http session manager
    still starts and stops.
    """

    def __init__(self, app: Any, token: str) -> None:
        self._app = app
        self._expected = f"Bearer {token}".encode()

    async def __call__(self, scope: dict[str, Any], receive: Any, send: Any) -> None:
        if scope["type"] == "http":
            presented = dict(scope.get("headers") or []).get(b"authorization", b"")
            if not secrets.compare_digest(presented, self._expected):
                response = PlainTextResponse(
                    "Unauthorized", status_code=401, headers={"WWW-Authenticate": "Bearer"}
                )
                await response(scope, receive, send)
                return
        await self._app(scope, receive, send)


class ToolRegistry:
    def __init__(self, client: ExchangeClient) -> None:
        self.client = client
        self._specs = {spec.name: spec for spec in TOOL_SPECS}
        self._response_adapters = {
            spec.name: TypeAdapter(spec.response_model)
            for spec in TOOL_SPECS
            if spec.response_model is not None
        }

    def call(self, name: str, arguments: dict[str, Any] | None = None) -> tuple[Any, bool]:
        arguments = dict(arguments or {})
        spec = self._specs.get(name)
        if not spec:
            error = APIError("not_found", f"unknown tool: {name}")
            return error.to_dict(), True
        return self._run(name, name, lambda: spec.handler(self.client, arguments))

    def call_followup(self, name: str, arguments: dict[str, Any], payload: Any) -> tuple[Any, bool]:
        """Run the read-only second phase of a tool (ToolSpec.followup)."""
        followup = self._specs[name].followup
        assert followup is not None, f"{name} has no follow-up"
        return self._run(
            name, f"{name}.followup", lambda: followup(self.client, dict(arguments), payload)
        )

    def _run(self, name: str, label: str, handler: Callable[[], Any]) -> tuple[Any, bool]:
        started = time.perf_counter()
        # The hook in exchange_client/base.py reports each EWS HTTP request into
        # this accumulator; duration_ms minus ews_ms is the time spent in this
        # codebase rather than on the wire.
        ews = telemetry.start_collecting()
        try:
            result = handler()
            adapter = self._response_adapters.get(name)
            if adapter is not None:
                result = dump_model(adapter.validate_python(result))
            duration_ms = round((time.perf_counter() - started) * 1000)
            logger.info(
                "tool=%s status=ok duration_ms=%s ews_requests=%s ews_ms=%s",
                label,
                duration_ms,
                ews.requests,
                round(ews.total_ms),
            )
            return result, False
        except Exception as exc:
            api_error = normalize_exception(exc)
            # The backend wraps unexpected exceptions in InternalError; the
            # innermost cause is the one whose type and frames point at the bug.
            root = exc
            seen = {id(root)}
            while root.__cause__ is not None and id(root.__cause__) not in seen:
                root = root.__cause__  # type: ignore[assignment]
                seen.add(id(root))
            duration_ms = round((time.perf_counter() - started) * 1000)
            logger.warning(
                "tool=%s status=error duration_ms=%s ews_requests=%s ews_ms=%s error=%s "
                "exception_type=%s",
                label,
                duration_ms,
                ews.requests,
                round(ews.total_ms),
                api_error.code,
                type(root).__name__,
            )
            if api_error.code == "internal_error":
                # Preserve actionable code locations without formatting the raw
                # exception value, which may contain SOAP, addresses or hostnames.
                frames = traceback.extract_tb(root.__traceback__)
                logger.error(
                    "tool=%s internal_trace=%s",
                    label,
                    " <- ".join(
                        f"{frame.filename}:{frame.lineno}:{frame.name}" for frame in frames
                    ),
                )
            return api_error.to_dict(), True


def build_registry(
    settings: Settings | None = None, client: ExchangeClient | None = None
) -> ToolRegistry:
    settings = settings or get_settings()
    configure_logging(settings)
    client = client or ExchangeClient(settings=settings, backend=build_default_backend(settings))
    return ToolRegistry(client)


def build_mcp_server(settings: Settings | None = None, client: ExchangeClient | None = None) -> Any:
    try:
        from mcp.server.fastmcp import FastMCP
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("mcp package is required to run the server") from exc

    settings = settings or get_settings()
    registry = build_registry(settings=settings, client=client)
    server = FastMCP("outlook-ews-mcp", host=settings.mcp_http_host, port=settings.mcp_http_port)
    register_mcp_tools(server, registry, TOOL_SPECS, ToolGateway(settings))
    return server


def main() -> None:
    settings = get_settings()
    server = build_mcp_server(settings=settings)
    transport = settings.mcp_transport
    logger.info("outlook-ews-mcp %s starting (transport=%s)", __version__, transport)

    if transport == "stdio":
        server.run()
        return

    # FastMCP.run() has no hook for authentication, so the HTTP transports are
    # served here: the transport's ASGI app, wrapped in the token check.
    app = server.streamable_http_app() if transport == "streamable-http" else server.sse_app()
    assert settings.mcp_http_auth_token is not None  # enforced by Settings
    uvicorn.run(
        BearerTokenMiddleware(app, settings.mcp_http_auth_token.get_secret_value()),
        host=settings.mcp_http_host,
        port=settings.mcp_http_port,
    )
