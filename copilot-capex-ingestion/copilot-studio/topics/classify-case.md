# ClassifyCase topic

Runs **after** ProcessCase has populated `Topic.CaseFacts`.

## Trigger

- User asks about CapEx, OpEx, classification, rationale, WBSE, or expense treatment
- `Topic.IngestStatus` is `ready` or `partial`

## Steps

1. **Condition:** `IsBlank(Topic.CaseFacts)` → redirect to ProcessCase topic
2. Invoke **Custom Prompt tool:** `ClassificationRationale`
   - Input `CaseFacts`: `Topic.CaseFacts` (JSON string)
   - Input `PolicyContext`: from knowledge source description or static org policy variable
3. Parse JSON output → set `Topic.ClassificationResults`
4. Message node: render `overall_summary` and bullet list of classifications with citations
5. **Do not** attach original files to this topic

## Token guardrail

If `Len(Topic.CaseFacts) > 50000`, call flow `TrimCaseFactsForPrompt` before classification (see token-guardrails.md).
