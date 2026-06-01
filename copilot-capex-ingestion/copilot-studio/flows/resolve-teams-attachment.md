# Agent Flow: ResolveTeamsAttachment

Use when `First(System.Activity.Attachments).Content` is empty on Microsoft Teams.

## Inputs

| Name | Type |
|------|------|
| attachmentName | Text |
| channelDataJson | Text — `JSON(System.Activity.ChannelData)` |

## Actions

1. **Parse JSON** — channelDataJson
2. **Condition** — Content already in attachment from Copilot (skip if populated upstream)
3. **Get file metadata** — Microsoft Teams / SharePoint connector using path from channelData
4. **Get file content** — base64
5. **Respond** — `contentBase64`, `fileName`

## Topic usage

Before IngestCaseFiles:

```
If(IsBlank(First(System.Activity.Attachments).Content),
   Run ResolveTeamsAttachment,
   Set attachment content from flow output)
```
