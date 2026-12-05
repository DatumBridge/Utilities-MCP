# API specification

Transport: MCP Streamable HTTP on `POST /mcp`. Health: `GET /health` → `{"status":"ok","service":"utilities-mcp"}`.

No authentication on the tool payloads. The platform gateway may still front the server.

Codec tools (`encode_base64`, `decode_base64`, `json_stringify`, `json_parse`) are specified in [MCP_TOOL_SPECIFICATION.md](MCP_TOOL_SPECIFICATION.md).

## Office tools

All six tools return:

| Field | Type | Notes |
|-------|------|-------|
| success | boolean | |
| content_base64 | string | Present on success. Standard Base64. |
| file_name | string | Present on success. |
| mime_type | string | OOXML MIME for the format. |
| byte_length | integer | Decoded size. |
| replacements | integer or null | Set on Word and PowerPoint updates that passed `replacements`. |
| error | object | On failure: `error_code`, `error_message`, `retryable` (false), `original_provider_error` (null). |

| Tool | Required input | Edit order |
|------|----------------|------------|
| `create_docx` | title, paragraphs, or tables | title, paragraphs, tables |
| `update_docx` | `content_base64` plus one edit | replacements, then append |
| `create_xlsx` | `sheets` | one sheet per item |
| `update_xlsx` | `content_base64` plus one edit | add sheets, set cells, append rows |
| `create_pptx` | `slides` | one slide per item |
| `update_pptx` | `content_base64` plus one edit | replacements, titles, append slides |
| `merge_office_template` | `content_base64` plus `fields` or `rows` | replace `{{key}}`, then append Excel rows |

Argument samples and error messages: `registry_docs/<tool>.md`.

## Error codes

Office: `VALIDATION_ERROR`, `INVALID_BASE64` (update and `merge_office_template`), `INVALID_OFFICE_FILE`. The envelope includes `original_provider_error: null`.

Codec: `VALIDATION_ERROR`, `UNSUPPORTED_ENCODING`, `INVALID_BASE64`, `UTF8_DECODE_ERROR`, `JSON_ENCODE_ERROR`, `JSON_PARSE_ERROR`. That envelope has no `original_provider_error`.

Every code is `retryable: false`. A missing schema-required argument is JSON-RPC `-32602` before the handler runs. Audience on every tool is `staff` / `none`. Samples and cases: `registry_docs/<tool>.md`.
