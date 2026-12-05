"""Guard for the one pydantic *experimental* API we depend on.

mcp_tools.py uses pydantic.experimental.missing_sentinel.MISSING to tell "field
omitted" from "field set to None" in PATCH-style tools. Experimental modules can
change in any minor release; if this test fails after a pydantic bump, the
sentinel semantics changed and mcp_tools.bind_mcp_tool needs attention.
"""

from __future__ import annotations

from pydantic import BaseModel
from pydantic.experimental.missing_sentinel import MISSING


def test_missing_sentinel_distinguishes_omitted_from_none() -> None:
    class Patch(BaseModel):
        note: str | None | MISSING = MISSING  # type: ignore[valid-type]

    assert Patch().model_dump() == {}
    assert Patch(note=None).model_dump() == {"note": None}
    assert Patch.model_validate({"note": MISSING}).model_dump() == {}
