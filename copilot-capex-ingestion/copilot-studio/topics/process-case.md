# ProcessCase topic — upload routing

Use this topic when the user uploads business case files or asks to analyze an uploaded case.

## Trigger

- **Primary:** Generative orchestration instruction: *When the user uploads files or asks to analyze a business case, call the ProcessCase topic.*
- **Secondary condition:** `CountRows(System.Activity.Attachments) > 0`

Capture attachments **immediately** on the same turn (before other messages).

## Variables

| Variable | Scope | Purpose |
|----------|-------|---------|
| `Topic.CaseFacts` | Topic (or bot) | Session JSON from Azure ingest |
| `Topic.WordFile` | Topic | Word attachment record |
| `Topic.ExcelFile` | Topic | Excel attachment record |
| `Topic.IngestStatus` | Topic | `pending` \| `ready` \| `partial` \| `failed` |
| `Topic.ConversationId` | Topic | From `System.Conversation.Id` or flow output |

## Flow (deterministic — do NOT use Code Interpreter on raw uploads here)

```
1. Set Topic.ConversationId = System.Conversation.Id

2. Condition: IsEmpty(System.Activity.Attachments)
   - True → Question node (File entity, Include file metadata) → re-check attachments
   - False → continue

3. ForAll(System.Activity.Attachments) → build routing table:
   - extension .doc / .docx → Word bucket
   - extension .xls / .xlsx / .xlsm → Excel bucket
   - other → Message: unsupported format; list doc/docx/xls/xlsx/xlsm

4. **Never** pass Word + Excel to a single Code Interpreter prompt.

5. If Excel bucket not empty:
   - Invoke Agent Flow: IngestCaseFiles (Excel files only first)
   - Merge returned caseFacts into Topic.CaseFacts

6. If Word bucket not empty:
   - Option A: Invoke same IngestCaseFiles flow with Word files only
   - Option B: Run Custom Prompt tool `WordExtractiveExtract` on Word text
   - Merge word_evidence into Topic.CaseFacts (do not replace excel section)

7. Set Topic.IngestStatus from API response

8. Message user:
   - ready: "Your business case files are processed. Ask about CapEx/OpEx classification."
   - partial: include warnings from CaseFacts
   - failed: ask user to re-upload docx/xlsx or save xlsm after macros recalc

9. Route follow-up questions to ClassifyCase topic — **do not re-attach files**
```

## Power Fx — attachment to flow (single file)

```powerfx
{
  contentBytes: First(System.Activity.Attachments).Content,
  name: First(System.Activity.Attachments).Name
}
```

## Power Fx — split by extension (conceptual)

Use a Set variable node with ForAll over `System.Activity.Attachments` and filter by `EndsWith(Lower(Name), ".xlsx")` etc.

## Agent instruction (Generative AI)

```
When Topic.CaseFacts is populated, answer CapEx/OpEx questions using ClassifyCase tool only.
Do not invoke Code Interpreter on uploaded xlsx/xlsm/docx files directly.
Do not ask the user to re-upload files unless IngestStatus is failed.
```
