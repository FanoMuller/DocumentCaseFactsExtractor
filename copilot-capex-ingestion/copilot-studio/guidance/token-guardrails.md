# Token guardrails and channel handling

## Conversation token limits (`OpenAIModelTokenLimit`)

Each turn sends: chat history + system instructions + tool outputs + any re-attached files.

### Do

| Guardrail | Implementation |
|-----------|----------------|
| Process uploads once | ProcessCase topic → store `Topic.CaseFacts` |
| Classify from JSON only | ClassifyCase uses CaseFacts, not raw attachments |
| Cap CaseFacts size | Azure function truncates word text (`CASEFACTS_MAX_WORD_CHARS`); flow trims line_items to top N by cost |
| Fresh thread guidance | After 15+ turns, message: "Start a new chat for a new business case" |
| Disable broad Work IQ on upload agent | Settings → Generative AI: narrow knowledge to CapEx/OpEx policy only |
| Split Word vs Excel ingest | Two flow calls or ordered batch — never CI on both |

### Do not

- Re-attach files on every follow-up question
- Run Code Interpreter on full `.xlsx` / `.xlsm` from generative orchestration
- Use abstractive Word summary as sole input for classification
- Pass both files to a single Code Interpreter prompt (unsupported)

## CaseFacts size trim (Agent Flow pseudo-steps)

```
Input: caseFactsJson (string), maxLineItems (number, default 100)

1. Parse JSON
2. If excel.line_items count > maxLineItems:
   - Sort by total_cost descending
   - Keep top maxLineItems
   - Append warning to warnings[]
3. If Len(word_full_text) > 80000:
   - Truncate word_full_text
   - Keep word_evidence array intact
4. Return trimmed JSON string
```

## Microsoft Teams attachment handling

Teams may leave `contentUrl` empty on attachments.

### Agent Flow: ResolveTeamsAttachment

```
Input: channelDataJson (string from JSON(System.Activity.ChannelData))

1. If attachment Content is populated → use Content (base64)
2. Else parse channelData for OneDrive / Teams file reference
3. Microsoft Teams - Get file / SharePoint Get file content
4. Output: contentBase64, fileName
```

### Copilot Studio topic

Before calling IngestCaseFiles, if channel is Teams and Content is blank:

```
Invoke ResolveTeamsAttachment
Set attachment Content from flow output
```

## User authentication

Code Interpreter (if used on CSV slices only) requires authenticated users in agent settings.

## Environment variables (Azure Function)

| Variable | Default | Purpose |
|----------|---------|---------|
| `CASEFACTS_MAX_WORD_CHARS` | 120000 | Word full text cap |
| `CASEFACTS_MAX_LINE_ITEMS` | 500 | Excel line item cap |
| `DOCUMENT_INTELLIGENCE_ENDPOINT` | — | Legacy `.doc` ingest |
| `DOCUMENT_INTELLIGENCE_KEY` | — | Legacy `.doc` ingest |
