from __future__ import annotations

from . import models
from .mcp_tools import ToolSpec
from .tools.calendar import (
    create_event,
    delete_events,
    find_free_slots,
    get_event,
    get_my_availability,
    list_calendars,
    list_events,
    list_room_lists,
    list_rooms,
    respond_to_invites,
    update_event,
)
from .tools.contacts import (
    create_contact,
    delete_contact,
    get_contact,
    search_contacts,
    update_contact,
)
from .tools.email import (
    add_attachment,
    categorize_emails,
    copy_emails,
    create_draft,
    create_folder,
    create_reply_draft,
    delete_attachment,
    delete_emails,
    delete_folder,
    forward_email,
    get_attachment,
    get_email_mime,
    get_emails,
    get_thread,
    list_categories,
    list_folders,
    mark_emails,
    move_emails,
    rename_folder,
    reply_email,
    search_emails,
    send_draft,
    send_email,
    update_draft,
)
from .tools.system import (
    create_inbox_rule,
    delete_inbox_rule,
    get_mailbox_info,
    get_out_of_office,
    list_delegates,
    list_inbox_rules,
    ping_exchange,
    set_out_of_office,
    update_inbox_rule,
)

_RULES_WARNING = (
    " WARNING: by default this can delete rules created in desktop Outlook. "
    "Check remove_outlook_rule_blob before making the change."
)

#: The single source of truth for every Outlook MCP tool: name, description,
#: handler, request/response schema, and MCP annotations all live together so
#: adding a tool means adding one entry here instead of touching N call sites.
TOOL_SPECS: list[ToolSpec] = [
    ToolSpec(
        "ping_exchange",
        "Check connectivity to Exchange",
        ping_exchange,
        response_model=models.PingResult,
        read_only=True,
    ),
    ToolSpec(
        "get_mailbox_info",
        "Get the mailbox address, display name, timezone (applied to times without an "
        "offset) and Exchange version",
        get_mailbox_info,
        response_model=models.MailboxInfo,
        read_only=True,
    ),
    ToolSpec(
        "list_delegates",
        "List mailbox delegates and their folder permission levels. Read-only: "
        "managing delegates is not supported by exchangelib.",
        list_delegates,
        response_model=list[models.DelegateInfo],
        read_only=True,
    ),
    ToolSpec(
        "list_inbox_rules",
        "List server-side inbox rules (the curated subset of conditions and "
        "actions this API models)",
        list_inbox_rules,
        response_model=list[models.InboxRule],
        read_only=True,
    ),
    ToolSpec(
        "create_inbox_rule",
        "Create a server-side inbox rule, e.g. move mail from a sender to a folder. "
        "Success returns id: null because EWS omits the new ID. Do not retry for this reason. "
        "To find the ID, match name, conditions and actions in list_inbox_rules." + _RULES_WARNING,
        create_inbox_rule,
        request_model=models.CreateInboxRuleRequest,
        response_model=models.InboxRule,
        destructive=True,
    ),
    ToolSpec(
        "update_inbox_rule",
        "Enable/disable an inbox rule or change its priority. Other fields are "
        "deliberately not updatable here." + _RULES_WARNING,
        update_inbox_rule,
        request_model=models.UpdateInboxRuleRequest,
        response_model=models.InboxRule,
        destructive=True,
    ),
    ToolSpec(
        "delete_inbox_rule",
        "Delete a server-side inbox rule by id." + _RULES_WARNING,
        delete_inbox_rule,
        request_model=models.DeleteInboxRuleRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "get_out_of_office",
        "Get the mailbox out-of-office (automatic reply) settings",
        get_out_of_office,
        response_model=models.OutOfOfficeSettings,
        read_only=True,
    ),
    ToolSpec(
        "set_out_of_office",
        "Set the mailbox out-of-office (automatic reply): disabled, enabled, or "
        "scheduled with a start/end window. Replaces all settings: an omitted reply text "
        "is cleared",
        set_out_of_office,
        request_model=models.OutOfOfficeSettings,
        response_model=models.OutOfOfficeSettings,
        destructive=True,
    ),
    ToolSpec(
        "get_emails",
        "Read one or more email IDs in input order, with per-item failures. "
        "Use unique_body=true for new text suitable for summaries. HTML and headers are opt-in. "
        "Text and HTML share a 100,000-character batch budget.",
        get_emails,
        request_model=models.GetEmailsRequest,
        response_model=models.GetEmailsResult,
        read_only=True,
    ),
    ToolSpec(
        "get_email_mime",
        "Export a message's raw RFC 822 MIME content, base64-encoded",
        get_email_mime,
        request_model=models.GetEmailMimeRequest,
        response_model=models.EmailMimeResult,
        read_only=True,
    ),
    ToolSpec(
        "get_thread",
        "Get the messages of a conversation, oldest first, each with only its new "
        "text as plain text (full text where Exchange has no unique body). Bodies share a "
        "100,000-character budget spent newest first; use get_emails for a full or "
        "HTML body. Pass the id of any message in the thread, or a conversation_id "
        "from a listing.",
        get_thread,
        request_model=models.GetThreadRequest,
        response_model=models.Thread,
        read_only=True,
    ),
    ToolSpec(
        "search_emails",
        "List or search emails in inbox by default. Use folder='all' (or '*') for all mail "
        "folders. Omit query and aqs to list, and omit since and before for any date. "
        "recipient_role='to' finds mail addressed directly to the mailbox owner, 'cc' finds "
        "mail where the owner is only copied. The role applies to the mailbox owner and "
        "excludes distribution-list delivery. Use query for a substring over subject/body/sender, "
        "or aqs by itself for server-side Advanced Query Syntax. For summaries, search with "
        "preview_chars=0 (300–500 if subjects are unclear), then call "
        "get_emails(ids=[...], unique_body=true) for the selected messages.",
        search_emails,
        request_model=models.SearchEmailsRequest,
        response_model=list[models.EmailSummary],
        read_only=True,
    ),
    ToolSpec(
        "send_email",
        "Send a new email immediately. Use create_draft to review before sending",
        send_email,
        request_model=models.SendEmailRequest,
        response_model=models.SendResult,
        destructive=True,
    ),
    ToolSpec(
        "reply_email",
        "Reply to an email and send it immediately: to the sender only, or to everyone "
        "with reply_all. Use create_reply_draft to review before sending",
        reply_email,
        request_model=models.ReplyEmailRequest,
        response_model=models.SendResult,
        destructive=True,
    ),
    ToolSpec(
        "forward_email",
        "Forward an email to new recipients and send it immediately",
        forward_email,
        request_model=models.ForwardEmailRequest,
        response_model=models.SendResult,
        destructive=True,
    ),
    ToolSpec(
        "move_emails",
        "Move one or more email IDs to another folder in one call. Per-item results: one "
        "bad id does not fail the rest. Moved items get new ids.",
        move_emails,
        request_model=models.BulkMoveEmailsRequest,
        response_model=models.BulkResult,
        destructive=True,
    ),
    ToolSpec(
        "copy_emails",
        "Copy one or more email IDs to another folder in one call, with per-item results.",
        copy_emails,
        request_model=models.BulkMoveEmailsRequest,
        response_model=models.BulkResult,
    ),
    ToolSpec(
        "delete_emails",
        "Delete one or more email IDs in one call, with per-item results. Soft-deletes to "
        "Deleted Items unless hard_delete is set.",
        delete_emails,
        request_model=models.BulkDeleteEmailsRequest,
        response_model=models.BulkResult,
        destructive=True,
    ),
    ToolSpec(
        "mark_emails",
        "Update read state, importance, or the follow-up flag for one or more email IDs in "
        "one call, with per-item results.",
        mark_emails,
        request_model=models.BulkMarkEmailsRequest,
        response_model=models.BulkResult,
        destructive=True,
    ),
    ToolSpec(
        "categorize_emails",
        "Set, add, or remove Outlook categories for one or more email IDs in one call, "
        "with per-item results.",
        categorize_emails,
        request_model=models.BulkCategorizeEmailsRequest,
        response_model=models.BulkResult,
        destructive=True,
    ),
    ToolSpec(
        "list_categories",
        "List Outlook categories with usage counts and colours from the mailbox master "
        "category list; without one, counts the categories on recent messages of folders.",
        list_categories,
        request_model=models.ListCategoriesRequest,
        response_model=list[models.CategoryUsage],
        read_only=True,
    ),
    ToolSpec(
        "list_folders",
        "List the mailbox folder tree or filter by name. Use the slash-separated display "
        "path to distinguish matches and the folder ID for subsequent operations.",
        list_folders,
        request_model=models.ListFoldersRequest,
        response_model=list[models.FolderInfo],
        read_only=True,
    ),
    ToolSpec(
        "create_folder",
        "Create a mailbox folder",
        create_folder,
        request_model=models.CreateFolderRequest,
        response_model=models.ActionResult,
    ),
    ToolSpec(
        "rename_folder",
        "Rename a mailbox folder. Refuses distinguished folders (Inbox, Sent Items, "
        "Calendar, etc.)",
        rename_folder,
        request_model=models.RenameFolderRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "delete_folder",
        "Delete a mailbox folder and everything in it. Soft-deletes to Deleted Items "
        "unless hard_delete is set. Refuses distinguished folders (Inbox, Sent Items, "
        "Calendar, etc.)",
        delete_folder,
        request_model=models.DeleteFolderRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "create_draft",
        "Save a new email to Drafts without sending it; returns the draft id for "
        "update_draft, add_attachment and send_draft",
        create_draft,
        request_model=models.DraftEmailRequest,
        response_model=models.ActionResult,
    ),
    ToolSpec(
        "create_reply_draft",
        "Create a reply-all draft in the original thread without sending. Supports HTML, "
        "{{mention:key}} tokens, additional To/CC recipients and attachments.",
        create_reply_draft,
        request_model=models.CreateReplyDraftRequest,
        response_model=models.ActionResult,
    ),
    ToolSpec(
        "update_draft",
        "Update an existing email draft. Omitted fields are left unchanged; "
        "'attachments', if given, replaces the draft's entire attachment set",
        update_draft,
        request_model=models.UpdateDraftRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "send_draft",
        "Submit a draft and verify its copy in Sent Items. sent_confirmed means the copy "
        "was found, not recipient delivery. submitted/submitted_unconfirmed must not be "
        "retried blindly. Returns the actual sent-copy mailbox and correlation ID.",
        send_draft,
        request_model=models.SendDraftRequest,
        response_model=models.SendResult,
        destructive=True,
    ),
    ToolSpec(
        "add_attachment",
        "Attach a local file to an existing message, typically a draft. The file "
        "must live under EXCHANGE_ATTACHMENT_ROOT.",
        add_attachment,
        request_model=models.AddAttachmentRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "delete_attachment",
        "Remove one attachment from a message by attachment id",
        delete_attachment,
        request_model=models.DeleteAttachmentRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "get_attachment",
        "Download a file attachment. Without save_path the content is returned inline, "
        "base64-encoded in content_base64; with save_path it is written to that directory "
        "under EXCHANGE_ATTACHMENT_ROOT, never overwriting an existing file, and saved_path "
        "is returned. Embedded Exchange items (downloadable=false) cannot be downloaded.",
        get_attachment,
        request_model=models.GetAttachmentRequest,
        response_model=models.AttachmentResult,
        # Not read_only: with save_path it writes a new file to local disk, and
        # readOnlyHint tells clients the tool leaves its environment untouched (some
        # auto-approve on it). Not destructive either: it never overwrites, only
        # creates. It leaves the mailbox alone, so it runs in parallel with reads.
        mailbox_read_only=True,
    ),
    ToolSpec(
        "list_events",
        "List up to limit calendar events in a time range, recurring occurrences expanded, "
        "without bodies. If mailbox shares only free/busy, events come from the "
        "availability service with an empty id and only time, status, subject and location",
        list_events,
        request_model=models.ListEventsRequest,
        response_model=list[models.CalendarEvent],
        read_only=True,
    ),
    ToolSpec(
        "get_event",
        "Get one calendar event by id, including its body",
        get_event,
        request_model=models.GetEventRequest,
        response_model=models.CalendarEvent,
        read_only=True,
    ),
    ToolSpec(
        "create_event",
        "Create a calendar event, optionally all-day or recurring. With attendees it is a "
        "meeting and invitations are sent immediately",
        create_event,
        request_model=models.CreateEventRequest,
        response_model=models.CreateEventResult,
        destructive=True,
    ),
    ToolSpec(
        "update_event",
        "Update a calendar event. Omitted fields stay unchanged; attendees are notified "
        "per send_updates (default all)",
        update_event,
        request_model=models.UpdateEventRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "find_free_slots",
        "Find up to limit non-overlapping slots of `duration` minutes where every attendee "
        "is free, checked in free/busy cells of up to 15 minutes. Attendees whose free/busy "
        "the server cannot see are listed in unknown_attendees (all_available=false) rather "
        "than blocking.",
        find_free_slots,
        request_model=models.FindFreeSlotsRequest,
        response_model=list[models.FreeSlot],
        read_only=True,
    ),
    ToolSpec(
        "delete_events",
        "Delete one or more calendar event IDs in one call, with per-item results. Meetings "
        "you organize are cancelled for attendees unless notify_attendees is false",
        delete_events,
        request_model=models.BulkDeleteEventsRequest,
        response_model=models.BulkResult,
        destructive=True,
    ),
    ToolSpec(
        "respond_to_invites",
        "Accept, tentatively accept or decline meeting invitations (calendar event ids); "
        "the organizer is notified. Per-item results",
        respond_to_invites,
        request_model=models.BulkRespondToInvitesRequest,
        response_model=models.BulkResult,
        destructive=True,
    ),
    ToolSpec(
        "get_my_availability",
        "Get busy periods (events not marked free) and the free gaps between them in a "
        "time range, recurring meetings included. Set mailbox to check a colleague's "
        "calendar. Fails with response_too_large when the range holds more than 1000 "
        "events; narrow the range then",
        get_my_availability,
        request_model=models.GetAvailabilityRequest,
        response_model=models.AvailabilityResult,
        read_only=True,
    ),
    ToolSpec(
        "list_calendars",
        "List your calendar folders; their ids work as calendar_id",
        list_calendars,
        response_model=list[models.CalendarInfo],
        read_only=True,
    ),
    ToolSpec(
        "list_room_lists",
        "List Room Finder room lists (groups of meeting rooms)",
        list_room_lists,
        response_model=list[models.RoomListInfo],
        read_only=True,
    ),
    ToolSpec(
        "list_rooms",
        "List the meeting rooms in a Room Finder room list",
        list_rooms,
        request_model=models.ListRoomsRequest,
        response_model=list[models.RoomInfo],
        read_only=True,
    ),
    ToolSpec(
        "search_contacts",
        "Search personal contacts and/or the global address list (GAL)",
        search_contacts,
        request_model=models.SearchContactsRequest,
        response_model=list[models.ContactSummary],
        read_only=True,
    ),
    ToolSpec(
        "get_contact",
        "Get a contact's full details by id",
        get_contact,
        request_model=models.GetContactRequest,
        response_model=models.ContactFull,
        read_only=True,
    ),
    ToolSpec(
        "create_contact",
        "Create a contact in your personal Contacts folder",
        create_contact,
        request_model=models.CreateContactRequest,
        response_model=models.ActionResult,
    ),
    ToolSpec(
        "update_contact",
        "Update a personal contact. Omitted fields stay unchanged; null clears a field",
        update_contact,
        request_model=models.UpdateContactRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
    ToolSpec(
        "delete_contact",
        "Delete a personal contact",
        delete_contact,
        request_model=models.DeleteContactRequest,
        response_model=models.ActionResult,
        destructive=True,
    ),
]
