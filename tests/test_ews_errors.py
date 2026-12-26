from __future__ import annotations

import pytest
from exchangelib.errors import ErrorItemNotFound

from outlook_mcp.errors import APIError, NotFoundError
from outlook_mcp.exchange_client import EWSExchangeBackend
from outlook_mcp.server import ToolRegistry


@pytest.fixture
def backend(settings) -> EWSExchangeBackend:
    return EWSExchangeBackend(settings)


def test_ews_errors_maps_raw_exceptions_and_chains_the_cause(backend) -> None:
    raw = ErrorItemNotFound("gone")

    with pytest.raises(NotFoundError) as excinfo, backend._ews_errors(item_id="abc"):
        raise raw

    assert excinfo.value.__cause__ is raw


def test_ews_errors_passes_api_errors_through_without_a_cause_cycle(backend) -> None:
    original = APIError("validation_error", "boom")

    with pytest.raises(APIError) as excinfo, backend._ews_errors():
        raise original

    assert excinfo.value is original
    assert original.__cause__ is None


def test_registry_survives_an_exception_that_is_its_own_cause(settings) -> None:
    """`raise err from err` used to hang ToolRegistry's walk of the cause chain."""

    class Backend:
        def ping_exchange(self):
            err = APIError("validation_error", "boom")
            raise err from err

    payload, is_error = ToolRegistry(Backend(), settings).call("ping_exchange", {})  # type: ignore[arg-type]

    assert is_error is True
    assert payload["error"] == "validation_error"
