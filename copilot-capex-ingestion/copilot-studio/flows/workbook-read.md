# ReadWorkbook — shared Agent Flow

Use this flow from **any** Copilot Studio agent that needs structured Excel context (not only CapEx/OpEx).

## HTTP action

- **Method:** POST
- **URL:** `https://<function-app>.azurewebsites.net/api/workbooks/read?code=<function-key>`
- **OpenAPI:** [workbook-read.openapi.yaml](workbook-read.openapi.yaml)

## Request body

```json
{
  "conversationId": "<System.Conversation.Id>",
  "profile": "classification",
  "files": [
    {
      "fileName": "<attachment name>",
      "contentBase64": "<attachment content bytes as base64>"
    }
  ]
}
```

### Profiles

| profile | Use when |
|---------|----------|
| `classification` | Financial / planning grids with roles, splits, rationale (maps full extractor) |
| `tabular` | Same engine; table rows omit monthly capex/opex column maps |
| `minimal` | Sheet list + project anchors (WBSE, ARI #) only — smallest payload |

## Response

Store `First(workbookContexts)` in a bot variable, e.g. `Topic.WorkbookContext` (JSON string).

```powerfx
Set(varWorkbookContext, First(workbookContexts))
```

## CapEx agent compatibility

The CapEx/OpEx bot can keep **POST /api/ingest** (Word + Excel → `CaseFacts`) or migrate Excel-only steps to **ReadWorkbook** and merge `facts` into prompts manually.

## Do not

- Run Code Interpreter on the raw xlsx in generative orchestration.
- Re-upload files on every follow-up turn once `WorkbookContext` is set.
