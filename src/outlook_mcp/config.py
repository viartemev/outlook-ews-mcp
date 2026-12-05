from __future__ import annotations

from functools import lru_cache
from pathlib import Path
from typing import Literal
from urllib.parse import urlparse

from pydantic import Field, SecretStr, field_validator, model_validator
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        case_sensitive=False,
        extra="ignore",
    )

    exchange_server: str = Field(alias="EXCHANGE_SERVER")
    exchange_username: str = Field(alias="EXCHANGE_USERNAME")
    exchange_password: SecretStr = Field(alias="EXCHANGE_PASSWORD")
    exchange_email_address: str | None = Field(default=None, alias="EXCHANGE_EMAIL_ADDRESS")
    exchange_verify_ssl: bool = Field(default=True, alias="EXCHANGE_VERIFY_SSL")
    #: Optional PEM bundle to verify the Exchange certificate against. Unset means
    #: the OS trust store is used automatically (see build_default_backend).
    exchange_ca_bundle: Path | None = Field(default=None, alias="EXCHANGE_CA_BUNDLE")
    exchange_auth_type: Literal["NTLM", "Basic"] = Field(
        default="NTLM",
        alias="EXCHANGE_AUTH_TYPE",
    )
    exchange_allow_insecure_basic_auth: bool = Field(
        default=False, alias="EXCHANGE_ALLOW_INSECURE_BASIC_AUTH"
    )
    exchange_version: str | None = Field(default=None, alias="EXCHANGE_VERSION")
    exchange_timeout: int = Field(default=30, alias="EXCHANGE_TIMEOUT", ge=1, le=300)
    #: Total wall-clock budget for ToolRegistry's own retry of read-only tools
    #: when Exchange reports itself busy (0 disables retries). Not passed to
    #: exchangelib's retry_policy, which is always FailFast -- see
    #: exchange_client/base.py and server.ToolRegistry._retry_read.
    exchange_max_retry_wait: int = Field(
        default=90, alias="EXCHANGE_MAX_RETRY_WAIT_SECONDS", ge=0, le=3600
    )
    # Only used as a fallback when Exchange reports a timezone as an unresolvable GUID
    # (not applied as a general default -- naive datetimes and all-day math use
    # account.default_timezone instead, see exchange_client/base.py).
    exchange_timezone_fallback: str = Field(
        default="Europe/Moscow", alias="EXCHANGE_TIMEZONE_FALLBACK"
    )
    exchange_impersonate_as: str | None = Field(default=None, alias="EXCHANGE_IMPERSONATE_AS")
    attachment_max_size_mb: int = Field(
        default=10, alias="EXCHANGE_ATTACHMENT_MAX_SIZE_MB", ge=1, le=100
    )
    attachment_max_count: int = Field(
        default=10, alias="EXCHANGE_ATTACHMENT_MAX_COUNT", ge=1, le=100
    )
    attachment_max_total_size_mb: int = Field(
        default=25, alias="EXCHANGE_ATTACHMENT_MAX_TOTAL_SIZE_MB", ge=1, le=500
    )
    attachment_root: Path | None = Field(default=None, alias="EXCHANGE_ATTACHMENT_ROOT")
    email_body_max_chars: int = Field(
        default=200_000, alias="EXCHANGE_EMAIL_BODY_MAX_CHARS", ge=1_000, le=5_000_000
    )
    email_mime_max_size_mb: int = Field(
        default=25, alias="EXCHANGE_EMAIL_MIME_MAX_SIZE_MB", ge=1, le=100
    )

    #: Appended to outgoing bodies (send/draft in html mode, or replies/forwards).
    #: There is no EWS API for server-side signatures, so this is configuration.
    signature_html: str | None = Field(default=None, alias="EXCHANGE_SIGNATURE_HTML")
    signature_text: str | None = Field(default=None, alias="EXCHANGE_SIGNATURE_TEXT")

    #: streamable-http is the MCP spec's HTTP transport; sse is its deprecated
    #: predecessor, kept for clients that have not moved yet.
    mcp_transport: Literal["stdio", "streamable-http", "sse"] = Field(
        default="stdio", alias="MCP_TRANSPORT"
    )
    mcp_http_host: str = Field(default="127.0.0.1", alias="MCP_HTTP_HOST")
    mcp_http_port: int = Field(default=8080, alias="MCP_HTTP_PORT", ge=1, le=65535)
    #: Static bearer token every HTTP request must present. Required for both HTTP
    #: transports: they expose the whole mailbox (read, send, delete) to anything
    #: that reaches the port -- loopback included, i.e. every local process.
    mcp_http_auth_token: SecretStr | None = Field(default=None, alias="MCP_HTTP_AUTH_TOKEN")
    #: How many read-only tool calls execute at once. Mutating calls always run
    #: exclusively -- one at a time, never overlapping a read -- regardless of
    #: this value; see ToolGateway. There is deliberately no per-call timeout --
    #: also see ToolGateway for why.
    mcp_max_concurrency: int = Field(default=4, alias="MCP_MAX_CONCURRENCY", ge=1, le=8)
    #: Hard cap on tool calls admitted at once (running + waiting for a worker).
    #: Once this many are already admitted, further calls are rejected immediately
    #: with a structured server_busy error instead of queuing indefinitely.
    mcp_max_queue_size: int = Field(default=20, alias="MCP_MAX_QUEUE_SIZE", ge=1, le=1000)

    log_level: Literal["DEBUG", "INFO", "WARNING", "ERROR"] = Field(
        default="INFO",
        alias="LOG_LEVEL",
    )
    log_file: Path | None = Field(default=None, alias="LOG_FILE")

    @field_validator(
        "exchange_email_address",
        "exchange_version",
        "exchange_impersonate_as",
        "exchange_ca_bundle",
        "attachment_root",
        "log_file",
        "mcp_http_auth_token",
        mode="before",
    )
    @classmethod
    def _blank_env_value_means_unset(cls, value: object) -> object:
        # .env.example ships optional settings as bare `NAME=` lines, and dotenv
        # delivers those as empty strings, not as missing keys. Without this,
        # Path-typed fields turn "" into Path(".") -- EXCHANGE_ATTACHMENT_ROOT
        # would silently sandbox attachments to the server's cwd instead of
        # staying disabled.
        if isinstance(value, str) and not value.strip():
            return None
        return value

    @field_validator("attachment_root")
    @classmethod
    def _attachment_root_must_be_absolute(cls, value: Path | None) -> Path | None:
        if value is not None and not value.is_absolute():
            raise ValueError("EXCHANGE_ATTACHMENT_ROOT must be an absolute path")
        return value

    @field_validator("log_file")
    @classmethod
    def _log_file_must_not_be_a_directory(cls, value: Path | None) -> Path | None:
        if value is not None and value.is_dir():
            raise ValueError(f"LOG_FILE is a directory, not a file: {value}")
        return value

    @field_validator("exchange_ca_bundle")
    @classmethod
    def _ca_bundle_must_exist(cls, value: Path | None) -> Path | None:
        if value is not None and not value.expanduser().is_file():
            raise ValueError(f"EXCHANGE_CA_BUNDLE file not found: {value}")
        return value.expanduser() if value is not None else None

    @property
    def exchange_tls_verify(self) -> bool | str:
        """Value for requests' `verify`: False, a CA bundle path, or True (default store)."""
        if not self.exchange_verify_ssl:
            return False
        if self.exchange_ca_bundle is not None:
            return str(self.exchange_ca_bundle)
        return True

    @model_validator(mode="after")
    def _reject_insecure_basic_auth(self) -> Settings:
        if self.exchange_auth_type != "Basic" or self.exchange_allow_insecure_basic_auth:
            return self
        scheme = urlparse(self.exchange_server).scheme.lower()
        if scheme == "http":
            raise ValueError(
                "EXCHANGE_AUTH_TYPE=Basic sends credentials in the clear over "
                "EXCHANGE_SERVER=http://... . Use an https:// endpoint, or set "
                "EXCHANGE_ALLOW_INSECURE_BASIC_AUTH=true to explicitly opt into "
                "sending Basic auth over plain HTTP (e.g. for a local/test server)."
            )
        return self

    @model_validator(mode="after")
    def _require_http_auth_token(self) -> Settings:
        if self.mcp_transport != "stdio" and self.mcp_http_auth_token is None:
            raise ValueError(
                f"MCP_TRANSPORT={self.mcp_transport} exposes the mailbox over HTTP and "
                "requires MCP_HTTP_AUTH_TOKEN; clients send it as "
                "`Authorization: Bearer <token>`. Generate one with `openssl rand -hex 32`."
            )
        return self


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    return Settings()  # type: ignore[call-arg]
