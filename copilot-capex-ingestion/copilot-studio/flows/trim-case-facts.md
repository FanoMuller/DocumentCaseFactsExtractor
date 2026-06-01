# Agent Flow: TrimCaseFactsForPrompt

Calls Azure Function `POST /api/trim` before ClassifyCase when CaseFacts is large.

## Input

| Name | Type |
|------|------|
| caseFactsJson | Text |
| maxLineItems | Number (default 100) |
| maxWordChars | Number (default 80000) |

## HTTP Body

```json
{
  "caseFacts": @{triggerBody()?['caseFactsJson']},
  "maxLineItems": 100,
  "maxWordChars": 80000
}
```

## Output

`trimmedCaseFactsJson` → replace `Topic.CaseFacts` before classification prompt.
