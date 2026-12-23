# outlook-mcp

Use Outlook with MCP via Exchange ActiveSync.

## Sign in

```sh
uv run --locked python -m outlook_eas_mcp.login
```

Sign-in saves your refresh token in the system keyring (Keychain on macOS).
If no keyring is available, it asks before saving the token as plain text in `.env`.

The server looks for the token in this order.

1. `OUTLOOK_MICROSOFT_REFRESH_TOKEN` in the environment
2. System keyring
3. `.env`

## Mail actions

Run the local stdio server with `uv run --locked outlook-eas-mcp`. It connects
to Exchange using the same sign-in as the existing mail tools.

| Tool                         | Behavior                                                                                                                                |
| ---------------------------- | --------------------------------------------------------------------------------------------------------------------------------------- |
| `outlook_reply_message`      | Send immediately to Reply-To or the sender. Set `reply_all=true` to include To and Cc, excluding the signed-in address and duplicates.  |
| `outlook_forward_message`    | Send the original message and attachments to `to`, with an optional note in `body`.                                                     |
| `outlook_set_message_flags`  | Supply one of `is_read`, `is_flagged` (follow-up), or `categories` per call. Categories replace the entire list. Pass `[]` to clear it. |
| `outlook_move_message`       | Move to a folder ID or well-known name such as `inbox`.                                                                                 |
| `outlook_delete_message`     | Move to Deleted Items. Messages already there cannot be purged with this tool.                                                          |
| `outlook_create_mail_folder` | Create a folder at the root or under `parent_folder_id`.                                                                                |
| `outlook_rename_mail_folder` | Rename a user-created mail folder without changing its parent.                                                                          |

Reply and forward accept IDs from list or search. For flags, move, and delete,
use the exact ID from `outlook_list_messages` in the source folder. After moving
or deleting a message, use the returned `message_id` or list the destination
folder again if Exchange omitted the new ID.
