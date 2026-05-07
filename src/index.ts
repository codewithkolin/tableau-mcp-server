import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import { parse } from "csv-parse/sync";
import { mkdir, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import PDFDocument from "pdfkit";
import * as XLSX from "xlsx";

// ── CONFIG ───────────────────────────────────────────────────────────────────
const TABLEAU_BASE_URL =
  "https://public.tableau.com/views/ExecutiveSalesforce_10_01_2";
const DEFAULT_SHEET = "SalesSummary";

// ── VALID FILTER VALUES ───────────────────────────────────────────────────────
const VALID_PRODUCTS = ["All", "MOL Standard", "MOL Premium", "MOL Mobile"];
const VALID_OPPORTUNITIES = ["All", "Software", "Services", "Maintenance"];

function buildFilterParams(
  productName?: string,
  opportunityType?: string,
  quarter?: string
): URLSearchParams {
  const params = new URLSearchParams();
  if (productName && productName !== "All") {
    params.set("Product Name", productName);
  }
  if (opportunityType && opportunityType !== "All") {
    params.set("Opportunity Type", opportunityType);
  }
  if (quarter && quarter.trim()) {
    params.set("Quarter of Close Date", quarter.trim());
  }
  return params;
}

function buildTableauCsvUrl(sheet: string = DEFAULT_SHEET, params?: URLSearchParams): string {
  const queryString = params?.toString() || "";
  return `${TABLEAU_BASE_URL}/${sheet}.csv?:showVizHome=no${queryString ? "&" + queryString : ""}`;
}

function buildTableauExportUrl(
  sheet: string = DEFAULT_SHEET,
  extension: "pdf" | "xlsx",
  params?: URLSearchParams
): string {
  const queryString = params?.toString() || "";
  return `${TABLEAU_BASE_URL}/${sheet}.${extension}?:showVizHome=no${queryString ? "&" + queryString : ""}`;
}

function sanitizeFilenamePart(value: string): string {
  return value.replace(/[^a-zA-Z0-9._-]/g, "_");
}

async function writePdfFromRows(
  outputPath: string,
  rows: Record<string, string>[],
  product: string,
  opportunity: string,
  quarter: string,
  sheet: string
): Promise<void> {
  const columns = rows.length > 0 ? Object.keys(rows[0]) : [];
  const doc = new PDFDocument({ margin: 40, size: "A4" });
  const chunks: Buffer[] = [];
  doc.on("data", (chunk: Buffer) => chunks.push(chunk));

  await new Promise<void>((resolve, reject) => {
    doc.on("error", reject);
    doc.on("end", async () => {
      try {
        await writeFile(outputPath, Buffer.concat(chunks));
        resolve();
      } catch (err) {
        reject(err);
      }
    });

    doc.fontSize(16).text("Sales Report Export", { underline: true });
    doc.moveDown(0.5);
    doc.fontSize(10).text(`Product: ${product}`);
    doc.text(`Opportunity: ${opportunity}`);
    doc.text(`Quarter: ${quarter || "All"}`);
    doc.text(`Sheet: ${sheet}`);
    doc.text(`Rows: ${rows.length}`);
    doc.moveDown(0.8);

    if (rows.length === 0) {
      doc.text("No data found for the selected filters.");
      doc.end();
      return;
    }

    const previewColumns = columns.slice(0, 5);
    doc.text(`Columns shown: ${previewColumns.join(", ")}`);
    doc.moveDown(0.6);

    let y = doc.y;
    doc.font("Helvetica-Bold").fontSize(9);
    doc.text(previewColumns.join(" | "), 40, y, { width: 520 });
    doc.font("Helvetica").fontSize(8);
    y += 14;

    for (const row of rows) {
      if (y > 780) {
        doc.addPage();
        y = 40;
        doc.font("Helvetica-Bold").fontSize(9);
        doc.text(previewColumns.join(" | "), 40, y, { width: 520 });
        doc.font("Helvetica").fontSize(8);
        y += 14;
      }
      const line = previewColumns.map((c) => row[c] ?? "").join(" | ");
      doc.text(line, 40, y, { width: 520, lineBreak: false });
      y += 12;
    }

    doc.end();
  });
}

// ── FETCH CSV WITH OPTIONAL FILTERS ──────────────────────────────────────────
async function fetchTableauData(
  sheet: string = DEFAULT_SHEET,
  productName?: string,
  opportunityType?: string
): Promise<Record<string, string>[]> {

  // Build URL with Tableau filter params
  const params = buildFilterParams(productName, opportunityType);

  const url = buildTableauCsvUrl(sheet, params);
  console.error(`Fetching: ${url}`);

  const response = await fetch(url, {
    headers: {
      "User-Agent": "Mozilla/5.0 (compatible; MCP-Server/1.0)",
      "Accept": "text/csv, text/plain, */*",
    },
  });

  if (!response.ok) {
    throw new Error(`HTTP ${response.status}: ${response.statusText}`);
  }

  const csvText = await response.text();

  const records = parse(csvText, {
    columns: true,
    skip_empty_lines: true,
    trim: true,
  });

  return records as Record<string, string>[];
}

// ── MCP SERVER ───────────────────────────────────────────────────────────────
const server = new Server(
  { name: "tableau-sales-mcp", version: "1.0.0" },
  { capabilities: { tools: {} } }
);

// ── LIST TOOLS ────────────────────────────────────────────────────────────────
server.setRequestHandler(ListToolsRequestSchema, async () => ({
  tools: [
    {
      name: "list_valid_options",
      description: "Show all valid product names and opportunity types",
      inputSchema: { type: "object", properties: {} },
    },
    {
      name: "list_columns",
      description: "List all column names available in the Tableau CSV",
      inputSchema: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Sheet name (default: SalesSummary)" },
        },
      },
    },
    {
      name: "health_check",
      description: "Verify Tableau endpoint reachability and return pass/fail diagnostics",
      inputSchema: {
        type: "object",
        properties: {
          sheet: { type: "string", description: "Sheet name (default: SalesSummary)" },
        },
      },
    },
    {
      name: "get_sales_data",
      description: "Get sales summary data filtered by product name and/or opportunity type. Returns columns: Quarter, Week, Customer Count, Transactions, Opportunity Quantity, Sales, Running Sum of Sales.",
      inputSchema: {
        type: "object",
        properties: {
          product_name: {
            type: "string",
            enum: VALID_PRODUCTS,
            description: "Filter by product. One of: All, MOL Standard, MOL Premium, MOL Mobile",
          },
          opportunity_type: {
            type: "string",
            enum: VALID_OPPORTUNITIES,
            description: "Filter by opportunity. One of: All, Software, Services, Maintenance",
          },
          quarter: {
            type: "string",
            description: "Optional: Filter by quarter e.g. '2015 Q2', '2014 Q4'",
          },
          sheet: { type: "string", description: "Sheet name (default: SalesSummary)" },
        },
      },
    },
    {
      name: "get_sales_summary",
      description: "Get aggregated totals: total sales, total transactions, total customers for a given filter",
      inputSchema: {
        type: "object",
        properties: {
          product_name: {
            type: "string",
            enum: VALID_PRODUCTS,
            description: "Filter by product. One of: All, MOL Standard, MOL Premium, MOL Mobile",
          },
          opportunity_type: {
            type: "string",
            enum: VALID_OPPORTUNITIES,
            description: "Filter by opportunity. One of: All, Software, Services, Maintenance",
          },
        },
      },
    },
    {
      name: "export_sales_report_pdf",
      description: "Export filtered Tableau SalesSummary report as PDF and save it locally",
      inputSchema: {
        type: "object",
        properties: {
          product_name: {
            type: "string",
            enum: VALID_PRODUCTS,
            description: "Filter by product. One of: All, MOL Standard, MOL Premium, MOL Mobile",
          },
          opportunity_type: {
            type: "string",
            enum: VALID_OPPORTUNITIES,
            description: "Filter by opportunity. One of: All, Software, Services, Maintenance",
          },
          quarter: {
            type: "string",
            description: "Optional quarter filter, e.g. 2015 Q2",
          },
          sheet: { type: "string", description: "Sheet name (default: SalesSummary)" },
          output_filename: {
            type: "string",
            description: "Optional output filename. Example: report.pdf",
          },
        },
      },
    },
    {
      name: "export_sales_report_excel",
      description: "Export filtered Tableau SalesSummary report as Excel and save it locally",
      inputSchema: {
        type: "object",
        properties: {
          product_name: {
            type: "string",
            enum: VALID_PRODUCTS,
            description: "Filter by product. One of: All, MOL Standard, MOL Premium, MOL Mobile",
          },
          opportunity_type: {
            type: "string",
            enum: VALID_OPPORTUNITIES,
            description: "Filter by opportunity. One of: All, Software, Services, Maintenance",
          },
          quarter: {
            type: "string",
            description: "Optional quarter filter, e.g. 2015 Q2",
          },
          sheet: { type: "string", description: "Sheet name (default: SalesSummary)" },
          output_filename: {
            type: "string",
            description: "Optional output filename. Example: report.xlsx",
          },
        },
      },
    },
  ],
}));

// ── CALL TOOL ─────────────────────────────────────────────────────────────────
server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;
  const sheet = (args?.sheet as string) || DEFAULT_SHEET;

  try {

    // ── list_valid_options ──
    if (name === "list_valid_options") {
      return {
        content: [{
          type: "text",
          text: [
            "📦 Valid Product Names:",
            VALID_PRODUCTS.map((p) => `  • ${p}`).join("\n"),
            "",
            "🎯 Valid Opportunity Types:",
            VALID_OPPORTUNITIES.map((o) => `  • ${o}`).join("\n"),
            "",
            "📊 Available CSV Columns:",
            "  • Quarter of Close Date",
            "  • Week of Close Date",
            "  • Customer Count",
            "  • Transactions",
            "  • Week of the Quarter Index",
            "  • Current Quarter Quota",
            "  • Opportunity Quantity",
            "  • Running Sum of Sales",
            "  • Sales",
          ].join("\n"),
        }],
      };
    }

    // ── list_columns ──
    if (name === "list_columns") {
      const data = await fetchTableauData(sheet);
      if (data.length === 0) return { content: [{ type: "text", text: "No data found." }] };
      const columns = Object.keys(data[0]);
      return {
        content: [{
          type: "text",
          text: `📋 Available columns (${columns.length}):\n${columns.map((c) => `  • ${c}`).join("\n")}`,
        }],
      };
    }

    // ── health_check ──
    if (name === "health_check") {
      const url = buildTableauCsvUrl(sheet);
      const start = Date.now();
      const response = await fetch(url, {
        headers: {
          "User-Agent": "Mozilla/5.0 (compatible; MCP-Server/1.0)",
          "Accept": "text/csv, text/plain, */*",
        },
      });
      const elapsedMs = Date.now() - start;

      if (!response.ok) {
        return {
          content: [{
            type: "text",
            text: [
              "❌ Tableau health check: FAIL",
              `HTTP status: ${response.status} ${response.statusText}`,
              `Sheet: ${sheet}`,
              `URL: ${url}`,
              `Latency: ${elapsedMs} ms`,
            ].join("\n"),
          }],
          isError: true,
        };
      }

      const csvText = await response.text();
      const records = parse(csvText, {
        columns: true,
        skip_empty_lines: true,
        trim: true,
      }) as Record<string, string>[];

      return {
        content: [{
          type: "text",
          text: [
            "✅ Tableau health check: PASS",
            `HTTP status: ${response.status} ${response.statusText}`,
            `Sheet: ${sheet}`,
            `Rows parsed: ${records.length}`,
            `URL: ${url}`,
            `Latency: ${elapsedMs} ms`,
          ].join("\n"),
        }],
      };
    }

    // ── get_sales_data ──
    if (name === "get_sales_data") {
      const product = (args?.product_name as string) || "All";
      const opportunity = (args?.opportunity_type as string) || "All";
      const quarterFilter = (args?.quarter as string) || "";

      if (!VALID_PRODUCTS.includes(product)) {
        return { content: [{ type: "text", text: `❌ Invalid product: "${product}". Valid: ${VALID_PRODUCTS.join(", ")}` }] };
      }
      if (!VALID_OPPORTUNITIES.includes(opportunity)) {
        return { content: [{ type: "text", text: `❌ Invalid opportunity: "${opportunity}". Valid: ${VALID_OPPORTUNITIES.join(", ")}` }] };
      }

      let data = await fetchTableauData(sheet, product, opportunity);

      // Optional client-side quarter filter
      if (quarterFilter) {
        data = data.filter((row) =>
          row["Quarter of Close Date"]?.toLowerCase().includes(quarterFilter.toLowerCase())
        );
      }

      if (data.length === 0) {
        return { content: [{ type: "text", text: `No data found for Product="${product}", Opportunity="${opportunity}"${quarterFilter ? `, Quarter="${quarterFilter}"` : ""}` }] };
      }

      const summary = [
        `✅ Results for Product="${product}", Opportunity="${opportunity}"${quarterFilter ? `, Quarter="${quarterFilter}"` : ""}`,
        `📊 Total rows: ${data.length}`,
        "",
        JSON.stringify(data, null, 2),
      ].join("\n");

      return { content: [{ type: "text", text: summary }] };
    }

    // ── get_sales_summary ──
    if (name === "get_sales_summary") {
      const product = (args?.product_name as string) || "All";
      const opportunity = (args?.opportunity_type as string) || "All";

      const data = await fetchTableauData(sheet, product, opportunity);

      if (data.length === 0) {
        return { content: [{ type: "text", text: `No data found for Product="${product}", Opportunity="${opportunity}"` }] };
      }

      // Parse numeric values (strip $, K, M, commas)
      const parseNum = (val: string): number => {
        if (!val) return 0;
        return parseFloat(val.replace(/[$KM,]/g, "").trim()) || 0;
      };

      const totalSales = data.reduce((sum, row) => sum + parseNum(row["Sales"]), 0);
      const totalTransactions = data.reduce((sum, row) => sum + parseNum(row["Transactions"]), 0);
      const totalCustomers = data.reduce((sum, row) => sum + parseNum(row["Customer Count"]), 0);
      const totalOpportunities = data.reduce((sum, row) => sum + parseNum(row["Opportunity Quantity"]), 0);

      const quarters = [...new Set(data.map((r) => r["Quarter of Close Date"]))].sort();

      return {
        content: [{
          type: "text",
          text: [
            `📊 Sales Summary — Product: "${product}" | Opportunity: "${opportunity}"`,
            `─────────────────────────────────────────`,
            `📅 Quarters covered : ${quarters.join(", ")}`,
            `🧾 Total rows        : ${data.length}`,
            `👥 Total Customers   : ${totalCustomers.toLocaleString()}`,
            `🔁 Total Transactions: ${totalTransactions.toLocaleString()}`,
            `📦 Total Opp Qty     : ${totalOpportunities.toLocaleString()}`,
            `💰 Total Sales       : $${totalSales.toFixed(0)}K`,
          ].join("\n"),
        }],
      };
    }

    // ── export_sales_report_pdf / export_sales_report_excel ──
    if (name === "export_sales_report_pdf" || name === "export_sales_report_excel") {
      const product = (args?.product_name as string) || "All";
      const opportunity = (args?.opportunity_type as string) || "All";
      const quarter = (args?.quarter as string) || "";
      const extension: "pdf" | "xlsx" = name === "export_sales_report_pdf" ? "pdf" : "xlsx";
      const rawFilename = (args?.output_filename as string) || "";

      if (!VALID_PRODUCTS.includes(product)) {
        return { content: [{ type: "text", text: `❌ Invalid product: "${product}". Valid: ${VALID_PRODUCTS.join(", ")}` }] };
      }
      if (!VALID_OPPORTUNITIES.includes(opportunity)) {
        return { content: [{ type: "text", text: `❌ Invalid opportunity: "${opportunity}". Valid: ${VALID_OPPORTUNITIES.join(", ")}` }] };
      }

      let rows = await fetchTableauData(sheet, product, opportunity);
      if (quarter) {
        rows = rows.filter((row) =>
          row["Quarter of Close Date"]?.toLowerCase().includes(quarter.toLowerCase())
        );
      }
      const exportsDir = path.join(process.cwd(), "exports");
      await mkdir(exportsDir, { recursive: true });

      const safeFileName = (rawFilename && rawFilename.trim())
        ? rawFilename.trim()
        : `sales_${sanitizeFilenamePart(sheet)}_${sanitizeFilenamePart(product)}_${sanitizeFilenamePart(opportunity)}${quarter ? "_" + sanitizeFilenamePart(quarter) : ""}.${extension}`;
      const filenameWithExt = safeFileName.toLowerCase().endsWith(`.${extension}`)
        ? safeFileName
        : `${safeFileName}.${extension}`;
      const outputPath = path.join(exportsDir, filenameWithExt);

      if (extension === "xlsx") {
        const worksheet = XLSX.utils.json_to_sheet(rows);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, sheet);
        XLSX.writeFile(workbook, outputPath);
      } else {
        await writePdfFromRows(outputPath, rows, product, opportunity, quarter, sheet);
      }

      const sourceUrl = buildTableauExportUrl(sheet, extension, buildFilterParams(product, opportunity, quarter));
      const statBytes = (await stat(outputPath)).size;

      return {
        content: [{
          type: "text",
          text: [
            `✅ Export complete (${extension.toUpperCase()})`,
            `Product: ${product}`,
            `Opportunity: ${opportunity}`,
            `Quarter: ${quarter || "All"}`,
            `Sheet: ${sheet}`,
            `Rows exported: ${rows.length}`,
            `Saved to: ${outputPath}`,
            `Size: ${statBytes} bytes`,
            `Source URL (filters): ${sourceUrl}`,
          ].join("\n"),
        }],
      };
    }

    return { content: [{ type: "text", text: `Unknown tool: ${name}` }] };

  } catch (error) {
    const errMsg = error instanceof Error ? error.message : String(error);
    return {
      content: [{ type: "text", text: `❌ Error: ${errMsg}` }],
      isError: true,
    };
  }
});

// ── START ─────────────────────────────────────────────────────────────────────
async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error("✅ Tableau MCP Server running...");
}

main().catch(console.error);
