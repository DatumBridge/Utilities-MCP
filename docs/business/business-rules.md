# Business rules

1. Utilities MCP stays a pure tool server. Office tools return bytes. They do not upload, email, or store the file.
2. Create and update Word (`.docx`), Excel (`.xlsx`), and PowerPoint (`.pptx`) only. Legacy `.doc`, `.xls`, and `.ppt` are out of scope.
3. Empty create or an update with no edit fails with `VALIDATION_ERROR`.
4. A replacement that matches no text, and no other edit, fails with `replacement matched no text`.
5. Excel strings are literal text. This server does not evaluate formulas.
6. The returned `content_base64` is the input to a storage tool when the user wants the file saved: Google Drive `upload_file`, or Office 365 `create_file` with `confirm=true`. Office 365 simple upload is 4 MiB. This server allows 8 MiB.
7. File names are base names with the matching extension. Paths are rejected.
8. Packages larger than 8 MiB are rejected.
9. Error codes are only `VALIDATION_ERROR`, `INVALID_BASE64`, and `INVALID_OFFICE_FILE`. All are `retryable: false`. `original_provider_error` is null because there is no provider.
10. Deep Agent guides in `registry_docs/<tool>.md` are the argument contract. Each guide has an audience row, a sample for every argument, success fields, and only the error codes that tool returns. Do not invent tokens or copy Base64 samples into a later call.
11. `merge_office_template` fills a master the caller already holds. It does not download OneDrive and it does not replace `create_docx` / `create_xlsx` when the user asked for a new file. Overlay values replace a key only when they are non-empty. Rows belong on Excel. Do not log the field values. A placeholder that matches nothing is `VALIDATION_ERROR` with message `replacement matched no text` (Word) or the longer Excel message. It is not a separate error code.
12. Audience for every tool is `staff`. Token is `none`. This server has no connected account.
13. Codec failures use `{error_code, error_message, retryable}` and omit `original_provider_error`. Office failures include `original_provider_error: null`. All of those codes are `retryable: false`. Missing a schema-required argument is JSON-RPC `-32602`. An optional argument that the handler still requires, such as encode input or an empty document, is `VALIDATION_ERROR`.
