from __future__ import annotations

from ..models import (
    AddAttachmentRequest,
    BulkCategorizeEmailsRequest,
    BulkDeleteEmailsRequest,
    BulkMarkEmailsRequest,
    BulkMoveEmailsRequest,
    CreateFolderRequest,
    CreateReplyDraftRequest,
    DeleteAttachmentRequest,
    DeleteFolderRequest,
    DraftEmailRequest,
    ForwardEmailRequest,
    GetAttachmentRequest,
    GetEmailMimeRequest,
    GetEmailsRequest,
    GetThreadRequest,
    ListCategoriesRequest,
    ListFoldersRequest,
    RenameFolderRequest,
    ReplyEmailRequest,
    SearchEmailsRequest,
    SendDraftRequest,
    SendEmailRequest,
    UpdateDraftRequest,
)
from .common import tool_handler

get_emails = tool_handler("get_emails", GetEmailsRequest)
get_email_mime = tool_handler("get_email_mime", GetEmailMimeRequest)
get_thread = tool_handler("get_thread", GetThreadRequest)
search_emails = tool_handler("search_emails", SearchEmailsRequest)
send_email = tool_handler("send_email", SendEmailRequest)
reply_email = tool_handler("reply_email", ReplyEmailRequest)
forward_email = tool_handler("forward_email", ForwardEmailRequest)
move_emails = tool_handler("move_emails", BulkMoveEmailsRequest)
copy_emails = tool_handler("copy_emails", BulkMoveEmailsRequest)
delete_emails = tool_handler("delete_emails", BulkDeleteEmailsRequest)
mark_emails = tool_handler("mark_emails", BulkMarkEmailsRequest)
categorize_emails = tool_handler("categorize_emails", BulkCategorizeEmailsRequest)
list_categories = tool_handler("list_categories", ListCategoriesRequest)
list_folders = tool_handler("list_folders", ListFoldersRequest)
create_folder = tool_handler("create_folder", CreateFolderRequest)
rename_folder = tool_handler("rename_folder", RenameFolderRequest)
delete_folder = tool_handler("delete_folder", DeleteFolderRequest)
create_draft = tool_handler("create_draft", DraftEmailRequest)
create_reply_draft = tool_handler("create_reply_draft", CreateReplyDraftRequest)
update_draft = tool_handler("update_draft", UpdateDraftRequest)
send_draft = tool_handler("send_draft", SendDraftRequest)
get_attachment = tool_handler("get_attachment", GetAttachmentRequest)
add_attachment = tool_handler("add_attachment", AddAttachmentRequest)
delete_attachment = tool_handler("delete_attachment", DeleteAttachmentRequest)
