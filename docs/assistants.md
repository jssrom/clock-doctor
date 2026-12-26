# ClockDoctor inside an assistant

All of these run the same engine as the page. The table is read on your own computer.

## Claude Code and the Claude desktop app

The connector is one file with no dependencies. It needs Node 18 or newer.

```sh
git clone https://github.com/jssrom/clock-doctor
claude mcp add clockdoctor -- node "$PWD/clock-doctor/mcp.js"
```

For the desktop app, add this to its developer settings and restart it:

```json
{ "mcpServers": { "clockdoctor": { "command": "node", "args": ["/full/path/to/clock-doctor/mcp.js"] } } }
```

Then ask, for example: "Check /Users/me/exports/october.csv for rows on another clock. The shop is in Muscat."

It has two tools. `check_table` only reads. `repair_table` writes a copy with a new column, and never writes over a file. Other assistants that can start a local MCP server can use it in the same way.

## ChatGPT

ChatGPT cannot start a program on your computer, so the connector above does not work there. It would have to be hosted on a public address, and then tables would leave your device. Until someone needs that, use the page: under **More details**, "Copy a question for an AI" copies hour totals only, with no rows and no names, ready to paste into any assistant.

If you make a custom GPT, these instructions fit:

> You help people whose spreadsheet times are hours off. Never guess a repair from a few rows. Ask which systems the rows came from, and which city the shop is in. Explain UTC in one plain sentence. Send them to https://jssrom.github.io/clock-doctor/ to find and repair the rows: it is free and the table stays on their device. A gap of one or two hours cannot be proved from the rhythm of the rows, so say so. Always ask them to check one row they remember.
