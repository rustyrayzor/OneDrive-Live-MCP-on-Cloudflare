# Word and Excel on OneDrive Personal

The connector creates and edits standard `.docx` and `.xlsx` files in the configured OneDrive folder. It edits the file package in memory and saves the whole file through [Microsoft Graph file upload](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content?view=graph-rest-1.0). It uses no Excel workbook session.

## Preview and save

The four tools appear on write-enabled connections with delegated `Files.ReadWrite` access. All examples below are previews.

1. For a new file, use a single filename with its extension. Omit `parentId` to use the configured root. For an existing file, get its ID from `search_onedrive` or `list_onedrive_folder`. Call `get_item_metadata` and copy the exact `eTag`, including any embedded quotation marks.
2. Omit `confirmed` or set it to `false`. A successful preview returns `dryRun: true` and a summary. It does not change the file. A create preview checks the destination folder and generates the file in memory. OneDrive checks for name conflicts when saving.
3. Review the target and changes with the user. After approval, submit the same arguments with `confirmed: true`. This flag comes from the client. Use client approval controls when an independent human decision is required.
4. Check the returned item and use `get_item_metadata` and `read_onedrive_file` to verify the result. Use the new eTag for later changes. If a request times out or the file changes, check the current version before retrying. A preview does not lock a file.

Replace the example IDs and tags below with values from your own connection. The examples use the server's tool names. A gateway may add a prefix.

## Word

### `create_word_document`

Each array entry becomes a plain paragraph. Use `\n` for a line break or `\t` for a tab inside a paragraph.

```json
{
  "parentId": "root",
  "name": "Project update.docx",
  "paragraphs": [
    "Project update",
    "Delivery status: Pending review",
    "Next step: Confirm the delivery date."
  ],
  "confirmed": false
}
```

### `edit_word_document`

```json
{
  "itemId": "WORD_ITEM_ID",
  "expectedETag": "\"WORD_ETAG\"",
  "replacements": [
    { "find": "Pending review", "replace": "Approved", "expectedCount": 1 }
  ],
  "confirmed": false
}
```

Each rule replaces every exact, case-sensitive match in ordinary body or table paragraphs. A match may span formatting runs. Inserted text inherits the first run’s formatting. The preview returns `matches` in request order. Use `expectedCount` to guard against changing more occurrences than intended. A missing match, count mismatch or overlapping replacement stops the entire edit.

Rules apply to the original text. They do not search text inserted by earlier rules. Use single-line search and replacement strings without tabs. An empty replacement removes the matching text. The editor skips unsupported structures such as fields, text boxes, headers and footers. It does not match across paragraph boundaries or explicit line breaks.

## Excel

### `create_excel_workbook`

```json
{
  "name": "Expenses.xlsx",
  "sheetName": "Expenses",
  "rows": [
    ["Item", "Cost", "Paid"],
    ["Travel", 42.50, false],
    ["Equipment", null, true]
  ],
  "confirmed": false
}
```

The tool creates one worksheet starting at A1. Strings, numbers and booleans retain their types. A null entry leaves the cell blank. Strings beginning with `=` stay literal. Send leading-zero codes and long identifiers as strings.

### `edit_excel_workbook`

```json
{
  "itemId": "EXCEL_ITEM_ID",
  "expectedETag": "\"EXCEL_ETAG\"",
  "sheetName": "Expenses",
  "changes": [
    { "cell": "C2", "value": true },
    { "cell": "B3", "value": 120.75 }
  ],
  "confirmed": false
}
```

Use the exact worksheet name and a single A1 address per change. The editor can fill missing rows and cells. Set `value` to `null` to clear a cell. It retains existing cell style attributes and preserves formulas elsewhere. Review the `cells` list in the preview. Duplicate addresses, merged cells, formula targets and multi-cell formula ranges are rejected. Excel must recalculate dependent formulas after an edit. Cached formula results may stay stale until recalculation.

## Limits

| Operation | Limits |
| --- | --- |
| Existing Office files | 8 MiB compressed, 16 MiB expanded, 512 ZIP entries, 2 MiB per parsed XML part and at most 60,000 opening angle brackets per parsed part |
| Word creation | 1–1,000 paragraphs, 256,000 characters in total |
| Word editing | 1–50 rules, 2,000 characters per search, 20,000 per replacement, 2,000 matches and 256,000 inserted characters in total |
| Excel creation | 1–1,000 rows, up to 500 entries per row and 5,000 cell entries in total |
| Excel editing | 1–250 distinct cells per call in a single named sheet, from A1 to XFD1048576 |
| Excel text and numbers | Up to 31 characters in a sheet name, 32,767 characters per cell and 256,000 input text characters in total. Integers of 16 digits or more require text. |

The package limits can be reached before the input limits. The editor accepts standard UTF-8 Office XML and rejects unsupported packages, including macros, signatures, embedded objects and external relationships. External hyperlinks can trigger that check. Protected files and Word documents with tracked changes are unsupported. The tool rewrites edited XML and repacks the file, so archive bytes can change even when formatting is preserved. For advanced layouts, keep an original copy and verify the result in Word or Excel.

## Local checks

With the project’s Node dependencies installed, run these commands from the repository root. The optional Python check requires `python-docx` and `openpyxl`.

```sh
node --import tsx --test test/office.test.ts
python scripts/check-office.py
```

The [Node tests](../test/office.test.ts) cover document edits, malformed archives, unsupported targets, previews, eTag conflicts and conditional writes through an in-memory MCP client and mock Microsoft Graph responses. The [Python check](../scripts/check-office.py) generates independent fixtures, passes them to the TypeScript editor and reopens edited and newly created files in memory. It checks split text runs, table contents, typed cells, styles, a second sheet and a preserved formula. Both checks run without a OneDrive account. They do not verify live Microsoft Graph behavior or visual layout in desktop Office.
