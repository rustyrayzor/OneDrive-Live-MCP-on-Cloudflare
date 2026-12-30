# OneDrive file operations

Use item IDs from search or a folder listing. The ID `root` refers to the configured folder. The connector protects that folder itself from renaming, deletion and sharing.

## Read tools

| Tool | What to supply and expect |
| --- | --- |
| `get_item_metadata` | Supply `itemId` to get current metadata, including the `eTag` needed for changes. |
| `get_drive_info` | No arguments. Returns drive-wide storage figures in bytes, even when access is limited to a folder. |
| `download_file` | Supply `itemId` and optional byte `length` (default 24,576, maximum 49,152). Decode each base64 fragment separately. Continue with `offset` set to `nextOffset` and `expectedETag` set to the returned `eTag`. Stop at a null offset. |
| `list_versions` | Supply a file's `itemId` for version IDs, sizes and dates. |
| `list_sharing_links` | Supply `itemId` to list direct sharing links. Set `includeUrls` to true only when the links themselves are needed. Anyone with an anonymous link can use it. |

For paginated results, pass `nextCursor` as `cursor` on the same tool and item within 15 minutes. If `hasMore` is true and no cursor is available, the listing is incomplete.

## Changes

Write tools require write mode, a Microsoft grant with delegated `Files.ReadWrite`, and `confirmed: true`. Ask the user to approve the specific action and target first. The flag is supplied by the calling agent. Use client approval controls for an independent human decision.

For existing items, provide `itemId` and the exact current `expectedETag` including any quotes. Uploads use `overwriteItemId` instead of `itemId`. The connector checks the tag before the operation. Microsoft does not document atomic tag enforcement on every endpoint. After a conflict, timeout or uncertain result, check OneDrive before trying again.

| Tool | Additional inputs and behavior |
| --- | --- |
| `create_folder` | Use a single `name` and optional `parentId` (defaults to `root`). Name conflicts fail. |
| `upload_file` | See transfer instructions below. |
| `move_item` | Supply a destination `parentId`, a new `name`, or both. |
| `copy_item` | Supply destination `parentId` and optional `name`. [Microsoft accepts copies asynchronously](https://learn.microsoft.com/en-us/graph/api/driveitem-copy?view=graph-rest-1.0). Verify the destination afterward. A name conflict can fail after acceptance. |
| `delete_item` | Moves the selected file or folder and its contents to the recycle bin. |
| `restore_version` | Supply `versionId` from the version list to restore its contents as a new current version. |
| `create_sharing_link` | Explicitly supply `scope` as `anonymous` and `type` as `view` or `edit`. Microsoft may return an existing link. |
| `revoke_sharing_link` | Supply `permissionId` for one direct link. Inherited links and direct user grants are excluded. |
| `invite_recipients` | Supply `recipients` as 1–20 email addresses, `role` as `read` or `write`, and `sendInvitation` as a boolean. Sign-in is required. False grants access without email. [Partial results](https://learn.microsoft.com/en-us/graph/api/driveitem-invite?view=graph-rest-1.0) require checking individual permissions before resending. |

## Uploads

For a new file, use `name` and optional `parentId`. For a replacement, use only `overwriteItemId` and `expectedETag` to identify the destination. Provide `data` as standard padded base64, or set `encoding` to `utf8` for plain text. Each call accepts at most 983,040 decoded bytes.

For [larger transfers](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0), split the original bytes into 327,680-byte chunks and base64-encode each separately. The final chunk may be shorter.

1. Send the first chunk with `totalBytes` for the full file and offset zero.
2. Repeat the original target, encoding, total size and confirmation with each new chunk and the previous response's `offset` and `uploadReceipt`. Keep the opaque receipt private and use it before `expires`.
3. When a non-final response is lost, malformed or reports a transient error or duplicate fragment, the connector can query [Microsoft's upload session status](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0#example-6-resuming-an-in-progress-upload) once. If `retryChunk` is true, the session still needs the same bytes. Wait briefly, then supply the same fragment at the returned offset with the new receipt, even for offset zero. Otherwise continue from the returned offset. Stop if progress stays stalled or the connector cannot confirm the next offset.
4. Stop when `complete` is true. Both single and chunked uploads read the saved file's metadata back from OneDrive to check the item ID, folder, name, file type, size and current eTag. This checks metadata only. Download the file to verify its contents if necessary.

The connector never automatically replays a transfer. A lost final response or a failed metadata check can mean the file was already saved. Inspect the destination and current version before retrying or restarting an expired session.

Chunked transfers require a client able to pass the encoded payload and receipt intact. File contents, metadata and explicitly requested links can enter the client's conversation history.
