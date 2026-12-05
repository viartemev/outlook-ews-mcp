from __future__ import annotations


def test_search_contacts(registry) -> None:
    result, is_error = registry.call("search_contacts", {"query": "ivan"})
    assert is_error is False
    assert result[0]["display_name"] == "Ivan Ivanov"


def test_get_contact(registry) -> None:
    result, is_error = registry.call("get_contact", {"id": "contact-1"})
    assert is_error is False
    assert result["id"] == "contact-1"
    assert result["email_addresses"][0]["address"] == "ivan@example.com"


def test_create_update_delete_contact(registry) -> None:
    created, _ = registry.call(
        "create_contact", {"display_name": "New Contact", "email": "new@example.com"}
    )
    updated, _ = registry.call("update_contact", {"id": "contact-1", "display_name": "Updated"})
    deleted, _ = registry.call("delete_contact", {"id": "contact-1"})

    assert created["status"] == "created"
    assert updated["status"] == "updated"
    assert deleted["status"] == "deleted"
