# outlook-eas-mcp

Use Outlook mail from an MCP client.

## Supported versions

- Exchange ActiveSync 16.1
- Python 3.11.10 or later
- FastMCP 4.1.0 or later

## Setup

Run these commands from the project folder with `uv`.

1. Sign in to Outlook.

   ```sh
   uv run --locked python -m outlook_eas_mcp.login
   ```

2. Use this command in your MCP client to start the local server over stdio.

   ```sh
   uv run --locked outlook-eas-mcp
   ```

Sign-in saves your refresh token in the system keyring (Keychain on macOS).
If no keyring is available, it asks before saving the token as plain text in `.env`.

The server checks `OUTLOOK_MICROSOFT_REFRESH_TOKEN` in your environment first,
then the system keyring, then `.env`.

## Tools

### Read mail

| Tool | What it does |
| --- | --- |
| `outlook_get_profile` | Show the signed-in user's profile. |
| `outlook_list_mail_folders` | List folders and their IDs. |
| `outlook_list_messages` | List message summaries in a folder. |
| `outlook_search_messages` | Find messages by text. |
| `outlook_get_message` | Read a full message and see who received it. |
| `outlook_list_attachments` | Show attachment details without downloading files. |
| `outlook_fetch_attachment` | Download an attachment to a temporary folder on the server. |

### Work with drafts

| Tool | What it does |
| --- | --- |
| `outlook_list_drafts` | List saved drafts. |
| `outlook_create_draft` | Save a new draft for review. |
| `outlook_update_draft` | Edit a saved draft. |
| `outlook_add_attachments` | Attach local files to a saved draft. |

### Send mail

These tools send mail immediately.

| Tool | What it does |
| --- | --- |
| `outlook_send_draft` | Send a saved draft and remove it from Drafts. |
| `outlook_send_email` | Send a new email. |
| `outlook_reply_message` | Reply to a message. Set `reply_all=true` to reply to all. |
| `outlook_forward_message` | Forward a message with its attachments and an optional note. |

### Organize mail

| Tool | What it does |
| --- | --- |
| `outlook_move_message` | Move a message to a folder by ID or a name like `inbox`. |
| `outlook_delete_message` | Move a message to Deleted Items. You can't permanently delete it with this tool. |
| `outlook_set_message_flags` | Change read status, set a follow-up flag, or replace all categories. Change one at a time. Use `[]` to clear categories. |
| `outlook_create_mail_folder` | Create a folder or subfolder. |
| `outlook_rename_mail_folder` | Rename a folder you created. |

For replies and forwards, use a message ID from a list or search.
To move, delete, or flag a message, use its ID from `outlook_list_messages` in the current folder.
After a move or deletion, use the new `message_id` or list the destination folder again.
