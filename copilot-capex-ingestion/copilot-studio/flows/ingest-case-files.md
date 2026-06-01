# Agent Flow: IngestCaseFiles

Cloud flow triggered from Copilot Studio **ProcessCase** topic.

## Trigger

- **When an agent flow is triggered** (Copilot Studio)
- Or **When Copilot Studio calls an action**

## Inputs

| Name | Type | Source (Power Fx) |
|------|------|-------------------|
| conversationId | Text | `System.Conversation.Id` |
| userId | Text | `System.User.Id` (if available) |
| files | Array | See below |

### Building `files` array (multiple attachments)

Use **Compose** action with JSON from a prior **Select** over attachments:

```json
{
  "fileName": "@{items('Apply_to_each')?['Name']}",
  "contentBase64": "@{items('Apply_to_each')?['Content']}"
}
```

For a **single Excel-first** call, filter attachments where extension is `.xlsx`, `.xlsm`, or `.xls`.

Repeat flow for Word-only files (`.doc`, `.docx`) in a second invocation.

## Actions

1. **HTTP** — POST `{AZURE_FUNCTION_URL}/api/ingest?code={FUNCTION_KEY}`
   - Headers: `Content-Type: application/json`
   - Body:

```json
{
  "conversationId": "@{triggerBody()?['conversationId']}",
  "userId": "@{triggerBody()?['userId']}",
  "files": @{triggerBody()?['files']}
}
```

2. **Parse JSON** — Body from HTTP `caseFacts`

3. **Respond to Copilot** (or return to topic)
   - `caseFacts` → stringified JSON for `Topic.CaseFacts`
   - `ingestStatus` → `ready` if no errors, else `partial`
   - `errors` → array

## Output to topic

Map `caseFacts` to topic variable `Topic.CaseFacts` (Text / JSON string).

Merge strategy when called twice (Excel then Word): use Power Fx `Patch` or a small **Merge CaseFacts** child flow that concatenates `files`, `word_evidence`, and preserves `excel`.
