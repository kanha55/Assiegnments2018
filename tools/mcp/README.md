# Microsoft Teams MCP Server

This project includes a local MCP server that lets Cursor post messages to a
Microsoft Teams webhook without storing the webhook URL in git.

## Configure the webhook

1. Create an incoming webhook or Teams Workflow URL in Microsoft Teams.
2. Set the secret in the environment that starts Cursor:

   ```bash
   export TEAMS_WEBHOOK_URL="https://your-teams-webhook-url"
   ```

   Alternatively, store the URL in a local secret file and set:

   ```bash
   export TEAMS_WEBHOOK_URL_FILE="/absolute/path/to/teams-webhook-url.txt"
   ```

3. Restart Cursor or reload MCP servers so `.cursor/mcp.json` starts this
   server.

The MCP tool is named `post_teams_message`. It accepts:

```json
{
  "title": "Optional heading",
  "text": "Message body. Teams supports a subset of Markdown."
}
```

Do not commit webhook URLs or local secret files.
