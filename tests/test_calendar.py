from __future__ import annotations

from datetime import UTC, datetime


def test_list_events(registry) -> None:
    result, is_error = registry.call(
        "list_events",
        {
            "start": datetime(2026, 4, 8, 9, 0, tzinfo=UTC).isoformat(),
            "end": datetime(2026, 4, 8, 10, 0, tzinfo=UTC).isoformat(),
        },
    )
    assert is_error is False
    assert result[0]["subject"] == "Planning"


def test_get_event(registry) -> None:
    result, is_error = registry.call("get_event", {"id": "event-1"})
    assert is_error is False
    assert result["id"] == "event-1"


def test_create_event_validates_range(registry) -> None:
    result, is_error = registry.call(
        "create_event",
        {
            "subject": "Broken",
            "start": datetime(2026, 4, 8, 10, 0, tzinfo=UTC).isoformat(),
            "end": datetime(2026, 4, 8, 9, 0, tzinfo=UTC).isoformat(),
        },
    )

    assert is_error is True
    assert result["error"] == "validation_error"


def test_find_free_slots(registry) -> None:
    result, is_error = registry.call(
        "find_free_slots",
        {
            "attendees": ["user@example.com"],
            "duration": 60,
            "start": datetime(2026, 4, 8, 9, 0, tzinfo=UTC).isoformat(),
            "end": datetime(2026, 4, 8, 18, 0, tzinfo=UTC).isoformat(),
        },
    )
    assert is_error is False
    assert result[0]["all_available"] is True


def test_find_free_slots_start_at_23_00_does_not_overflow_hour(registry) -> None:
    """Regression guard: a slot starting at 23:00 must roll over into the next
    day instead of crashing (datetime.replace(hour=24) raises ValueError)."""
    result, is_error = registry.call(
        "find_free_slots",
        {
            "attendees": ["user@example.com"],
            "duration": 60,
            "start": datetime(2026, 4, 8, 23, 0, tzinfo=UTC).isoformat(),
            "end": datetime(2026, 4, 9, 6, 0, tzinfo=UTC).isoformat(),
        },
    )
    assert is_error is False
    assert result[0]["end"] == "2026-04-09T00:00:00Z"
