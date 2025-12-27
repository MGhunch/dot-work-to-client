# Dot Work-to-Client

Handles deliverables being sent to clients.

## What it does

When work is sent to a client:
- Increments the round counter
- Creates update record
- Sets "With Client" flag
- Returns folder path for SharePoint filing
- Flags if Round 3+ (potentially chargeable)

## Endpoint

`POST /work-to-client`

### Input

```json
{
  "jobNumber": "TOW 087",
  "emailContent": "Hi Sarah, please find attached the updated newsletter...",
  "attachmentNames": ["TOW 087 - Newsletter v2.pdf"],
  "externalRecipient": "sarah@tower.co.nz"
}
```

### Output

```json
{
  "jobNumber": "TOW 087",
  "jobName": "December Newsletter",
  "clientName": "Tower Insurance",
  "newRound": 2,
  "folderPath": "/TOW 087/Round 2/",
  "teamsPost": "SENT TO CLIENT | Round 2",
  "chargeableFlag": false,
  "updateText": "Round 2 newsletter sent for review",
  "updateCreated": true
}
```

## Environment Variables

- `ANTHROPIC_API_KEY` - Claude API key
- `AIRTABLE_API_KEY` - Airtable API key

## Deployment

Deploy to Railway. Add environment variables. Done.
