# Tableau MCP Server

An MCP (Model Context Protocol) server that lets AI agents — Claude, Cursor, or any MCP-compatible client — query a Tableau sales dashboard safely, without writing SQL or scraping the viz by hand.

It targets a Tableau Public "Executive Sales" dashboard (`SalesSummary` sheet) and exposes filtered reads, aggregate summaries, and PDF/Excel export as typed tools, instead of giving an agent raw access to the underlying data source.

## Why it exists

BI dashboards are built for humans clicking through filters. Agents need structured, predictable access — a fixed set of valid filter values, typed responses, and no ability to run arbitrary queries against the data.

## Tools

| Tool | Does |
|---|---|
| `list_valid_options` | Returns the valid product names and opportunity types the other tools accept |
| `list_columns` | Lists the column names available on a given sheet |
| `health_check` | Verifies the Tableau endpoint is reachable |
| `get_sales_data` | Filtered rows — product, opportunity type, quarter — returning Quarter, Week, Customer Count, Transactions, Opportunity Quantity, Sales, Running Sum of Sales |
| `get_sales_summary` | Aggregated totals (sales, transactions, customers) for a given filter |
| `export_sales_report_pdf` | Exports a filtered report as PDF, saved locally |
| `export_sales_report_excel` | Exports a filtered report as Excel, saved locally |

Valid filter values:
- **Product:** `All`, `MOL Standard`, `MOL Premium`, `MOL Mobile`
- **Opportunity type:** `All`, `Software`, `Services`, `Maintenance`
- **Quarter:** e.g. `2015 Q2`, `2014 Q4`

## Stack

TypeScript · [`@modelcontextprotocol/sdk`](https://www.npmjs.com/package/@modelcontextprotocol/sdk) · `csv-parse` · `pdfkit` (PDF export) · `xlsx` (Excel export) · `node-fetch`

## Setup

```bash
npm install
npm run build     # compiles to dist/
npm start          # runs the built server (stdio transport)
```

For local development:

```bash
npm run dev         # runs src/index.ts directly via ts-node
```

Point your MCP client (Claude Desktop, Cursor, etc.) at the built server's stdio entrypoint per your client's MCP server configuration.

## License

ISC

---

Part of [CodeWithKolin's public app lab](https://apps.codewithkolin.com/tableau-mcp) — built by [Suman Kumar](https://codewithkolin.com).
