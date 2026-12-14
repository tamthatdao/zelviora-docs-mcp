# zelviora-docs-mcp

An MCP server that lets an AI agent **create, read and edit Word (.docx), Excel (.xlsx) and PDF files on your own machine** — no upload, no cloud round-trip, no Office 365 licence.

The engine is a TypeScript document processor with no runtime dependencies: it parses OOXML itself, lays out pages itself and embeds font subsets into the PDF, so Vietnamese, Chinese and Japanese text keeps every accent. Documents never leave the disk they sit on.

## Tools (11)

| Tool | What it does |
|---|---|
| `docx_new` | New document from a template: `blank`, `sample`, `letter`, `resume`, `report` |
| `docx_open` | Open a real `.docx` from disk |
| `docx_read_text` | Plain-text dump of the open document |
| `docx_write_text` | Insert paragraphs (supports line breaks) |
| `docx_execute` | Run one of the engine's editing commands by id |
| `docx_save` | Write the document back to `.docx` |
| `docx_export_pdf` | Export PDF with embedded Unicode fonts |
| `xlsx_open` | Open an `.xlsx`, or create a workbook |
| `xlsx_set` | Write a cell or range; formulas start with `=` |
| `xlsx_read` | Read the used range as CSV |
| `xlsx_save` | Write the workbook back to `.xlsx` |

## Install

```bash
npm install -g zelviora-docs-mcp     # or run it with npx -y zelviora-docs-mcp
```

### Claude Desktop

`claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "zelviora-docs": {
      "command": "npx",
      "args": ["-y", "zelviora-docs-mcp"]
    }
  }
}
```

### Cursor

`~/.cursor/mcp.json` — same shape. On Windows use `cmd` with `/c npx -y zelviora-docs-mcp`.

### Any stdio MCP client (n8n, custom agents)

```bash
node mcp-server/server.mjs
```

The server speaks JSON-RPC 2.0 over stdin/stdout (`initialize`, `tools/list`, `tools/call`), protocol version `2025-06-18`.

## Verify it works

```bash
npm run probe
```

The probe pipes a scripted MCP session into the server and asserts every response: handshake, 11 tools listed, `docx_new` → `docx_write_text` → `docx_save` → `docx_export_pdf`, and an `xlsx_open` → `xlsx_set` → `xlsx_save` round-trip.

## Example

```
→ docx_new      { "template": "report" }
→ docx_write_text { "text": "Hợp đồng dịch vụ số 12/2026 — tiếng Việt có dấu" }
→ docx_save     { "path": "/tmp/contract.docx" }
→ docx_export_pdf { "path": "/tmp/contract.pdf" }

← { "ok": true, "path": "/tmp/contract.pdf", "bytes": 112808 }
```

## What it is not

- No real-time collaboration (no CRDT/OT).
- Not 100% MS Word parity: advanced fields, macros/VBA and complex SmartArt may differ.
- PDF editing is limited to viewing, forms and annotations; content reflow is not supported.

## Support, commercial license, integration

The engines are MIT. If you need the editor embedded in an existing product — with an invoice, a signed licence and a delivery date — that service is here: <https://zelviora-engines.pages.dev>

## License

MIT. See `LICENSE`.
