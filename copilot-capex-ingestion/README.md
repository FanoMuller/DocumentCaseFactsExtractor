# Copilot Studio CapEx/OpEx case ingestion

Session-scoped ingestion for user-uploaded **Word + Excel** business cases. Extracts structured **CaseFacts** JSON via an Azure Function (format router + anchor-based Excel parser), then classifies using Copilot Studio prompt tools — **not** raw Code Interpreter on full workbooks.

## Architecture

```
User upload (Teams/web)
  → ProcessCase topic (split Word / Excel)
  → Agent Flow IngestCaseFiles → POST /api/ingest
  → Azure Function (doc/docx/xls/xlsx/xlsm)
  → Topic.CaseFacts JSON
  → ClassifyCase prompt (CaseFacts + policy)
  → CapEx/OpEx rationale with citations
```

## Repository layout

| Path | Purpose |
|------|---------|
| [schemas/case-facts.schema.json](schemas/case-facts.schema.json) | CaseFacts JSON Schema |
| [schemas/case-facts.example.json](schemas/case-facts.example.json) | Example payload |
| [azure-function/](azure-function/) | Python Azure Function (`/api/ingest`, `/api/health`) |
| [copilot-studio/prompts/](copilot-studio/prompts/) | Custom prompt tool instructions |
| [copilot-studio/topics/](copilot-studio/topics/) | Topic authoring guides |
| [copilot-studio/guidance/token-guardrails.md](copilot-studio/guidance/token-guardrails.md) | Token + Teams guardrails |
| [copilot-studio/flows/ingest-case-files.openapi.yaml](copilot-studio/flows/ingest-case-files.openapi.yaml) | Flow HTTP contract |
| [tests/](tests/) | Unit tests |

## Format support

| Extension | Handler |
|-----------|---------|
| `.docx` | python-docx + heuristic word_evidence |
| `.doc` | Azure Document Intelligence (optional env vars) |
| `.xlsx`, `.xlsm` | openpyxl anchor extractor (same code path; macros not executed) |
| `.xls` | xlrd → in-memory xlsx → openpyxl |
| `.xlsb` | Not implemented — convert to xlsx |

## Deploy Azure Function

```bash
cd azure-function
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp local.settings.json.example local.settings.json
func start
```

Set app settings in Azure:

- `DOCUMENT_INTELLIGENCE_ENDPOINT` / `DOCUMENT_INTELLIGENCE_KEY` (optional, for `.doc`)
- `CASEFACTS_MAX_WORD_CHARS` (default 120000)
- `CASEFACTS_MAX_LINE_ITEMS` (default 500)

## Ingest API

**POST** `/api/ingest`

```json
{
  "conversationId": "conv-abc",
  "userId": "user-oid",
  "files": [
    {
      "fileName": "tracker.xlsm",
      "contentBase64": "<base64>"
    }
  ]
}
```

**Response:** `{ "caseFacts": { ... }, "errors": [] }`

Excel is processed before Word when both are sent in one batch (router orders excel files first).

## Copilot Studio setup

1. **Settings → Generative AI:** enable File uploads; disable broad Work IQ if it causes token errors.
2. Enable **user authentication** (required if using Code Interpreter on CSV slices only).
3. Create Agent Flow **IngestCaseFiles** → HTTP POST to function URL with JSON body per OpenAPI spec.
4. Create Custom Prompt tools from `copilot-studio/prompts/*.txt`.
5. Implement topics from `copilot-studio/topics/process-case.md` and `classify-case.md`.
6. Store `Topic.CaseFacts` after ingest; never re-attach files on follow-ups.

## Run tests

```bash
cd copilot-capex-ingestion
python -m venv .venv
source .venv/bin/activate
pip install -r azure-function/requirements.txt
python -m unittest discover -s tests -v
```

## XLSM note

Macros **do not run** in Azure Functions. Values reflect the **last saved** workbook state. Ask users to save after enabling macros if totals look stale.
