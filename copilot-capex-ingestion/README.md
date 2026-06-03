# Copilot Studio CapEx/OpEx case ingestion

Session-scoped ingestion for user-uploaded **Word + Excel** business cases. Extracts structured **CaseFacts** JSON via an Azure Function (format router + anchor-based Excel parser), then classifies using Copilot Studio prompt tools — **not** raw Code Interpreter on full workbooks.

**Shared Excel tool (any Copilot agent):** **POST** `/api/workbooks/read` returns agent-neutral **WorkbookContext** JSON (same parser, profiles: `classification` | `tabular` | `minimal`). See [workbook-read.md](copilot-studio/flows/workbook-read.md).

## Architecture

```
User upload (Teams/web)
  → ProcessCase topic (split Word / Excel)
  → Agent Flow IngestCaseFiles → POST /api/ingest
  → Azure Function (doc/docx/xls/xlsx/xlsm)
  → Topic.CaseFacts JSON
  → ClassifyCase prompt (CaseFacts + policy)
  → CapEx/OpEx rationale with citations

Any Copilot agent (Excel only):
  → Agent Flow ReadWorkbook → POST /api/workbooks/read?profile=…
  → Topic.WorkbookContext JSON
  → Agent prompt / tools (agent-specific)
```

## Repository layout

| Path | Purpose |
|------|---------|
| [schemas/case-facts.schema.json](schemas/case-facts.schema.json) | CaseFacts JSON Schema |
| [schemas/workbook-context.schema.json](schemas/workbook-context.schema.json) | WorkbookContext JSON Schema (shared Excel tool) |
| [schemas/case-facts.example.json](schemas/case-facts.example.json) | Example payload |
| [azure-function/](azure-function/) | Python Azure Function (`/api/ingest`, `/api/workbooks/read`, `/api/health`) |
| [azure-function/src/workbook_reader.py](azure-function/src/workbook_reader.py) | WorkbookContext adapter over `excel_extractor` |
| [copilot-studio/prompts/](copilot-studio/prompts/) | Custom prompt tool instructions |
| [copilot-studio/topics/](copilot-studio/topics/) | Topic authoring guides |
| [copilot-studio/guidance/token-guardrails.md](copilot-studio/guidance/token-guardrails.md) | Token + Teams guardrails |
| [copilot-studio/flows/ingest-case-files.openapi.yaml](copilot-studio/flows/ingest-case-files.openapi.yaml) | CaseFacts ingest OpenAPI |
| [copilot-studio/flows/workbook-read.openapi.yaml](copilot-studio/flows/workbook-read.openapi.yaml) | Shared ReadWorkbook OpenAPI |
| [tests/](tests/) | Unit tests |

## Files to ignore (not part of this project)

These paths are **not** required to build, deploy, or run the Azure Function. Do not commit them; they are listed in [.gitignore](.gitignore) (and the parent repo [.gitignore](../.gitignore) where noted).

| Ignore | Reason |
|--------|--------|
| `.venv/`, `__pycache__/`, `.python_packages/` | Local Python / Functions host artifacts |
| `azure-function/local.settings.json` | Secrets and local Azure Functions config (use `local.settings.json.example`) |
| `.azure/` | Azure Functions Core Tools cache |
| `*_extractor_output.json`, `extract-output/` | Generated JSON from manual test runs (e.g. FinPack debug output) |
| `*.xlsx`, `*.xlsm`, `*.xls`, `*.xlsb` inside this folder | Real customer/workbook uploads — test in memory or keep under `../ExcelParsing/` |
| `../ExcelParsing/` (repo root) | Sample FinPacks and extractor dumps for development only |
| `.DS_Store` | macOS metadata |

**What to commit:** `azure-function/src/`, `schemas/*.json`, `copilot-studio/`, `tests/`, `requirements.txt`, `host.json`, `local.settings.json.example`, and this README.

**What ships to Copilot / Azure:** only the Function app + OpenAPI connector specs — not Excel files or generated `finpack_extractor_output.json`.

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

## Workbook read API (shared across agents)

**POST** `/api/workbooks/read`

```json
{
  "conversationId": "conv-abc",
  "profile": "classification",
  "files": [
    {
      "fileName": "model.xlsx",
      "contentBase64": "<base64>"
    }
  ]
}
```

**Response:** `{ "workbookContexts": [ { ...WorkbookContext } ], "errors": [] }`

| Profile | Behavior |
|---------|----------|
| `classification` | Full extractor → tables with splits, rationale, policy matrices, aggregates |
| `tabular` | Same engine; table rows omit `capex_monthly` / `opex_monthly` |
| `minimal` | Visible sheets + anchor key-values (ARI #, WBSE, etc.) only |

Publish [workbook-read.openapi.yaml](copilot-studio/flows/workbook-read.openapi.yaml) as a **Custom Connector** reused by every bot that needs Excel context.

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
