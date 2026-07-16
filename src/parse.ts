// parse_document — read an existing file back into a spec. v1 supports xlsx
// (data + headers) via exceljs. pptx/docx element-level parsing is DEFERRED to a
// future Python worker (python-pptx/python-docx are the only libs that faithfully
// round-trip arbitrary decks/docs) — attempting them here would silently drop
// content, so we fail loudly instead.
import ExcelJS from "exceljs";
import type { Format, XlsxSpec } from "./spec.js";

export class UnsupportedParse extends Error {
  constructor(format: Format) {
    super(
      `parse_document does not support '${format}' in v1. Only xlsx is parsed today; ` +
        `high-fidelity pptx/docx parsing is deferred to the Python worker (see REQUIREMENT-053).`,
    );
    this.name = "UnsupportedParse";
  }
}

export async function parseDocument(format: Format, bytes: Buffer): Promise<XlsxSpec> {
  if (format !== "xlsx") throw new UnsupportedParse(format);

  const wb = new ExcelJS.Workbook();
  // exceljs's `load` types its own Buffer; cast through the actual parameter type
  // to bridge the @types/node Buffer generic mismatch.
  await wb.xlsx.load(bytes as unknown as Parameters<typeof wb.xlsx.load>[0]);

  const sheets: XlsxSpec["sheets"] = [];
  wb.eachSheet((ws) => {
    const rows: (string | number | boolean | null)[][] = [];
    ws.eachRow({ includeEmpty: false }, (row) => {
      // row.values is 1-indexed (index 0 is empty); slice it off.
      const values = Array.isArray(row.values) ? row.values.slice(1) : [];
      rows.push(
        values.map((v) => {
          if (v === null || v === undefined) return null;
          if (typeof v === "string" || typeof v === "number" || typeof v === "boolean") return v;
          // Rich text / formula / date cells -> best-effort string.
          if (typeof v === "object" && v !== null && "text" in v) return String((v as { text: unknown }).text);
          if (v instanceof Date) return v.toISOString();
          return String(v);
        }),
      );
    });
    sheets.push({ name: ws.name || `Sheet${sheets.length + 1}`, rows });
  });

  return { format: "xlsx", sheets: sheets.length > 0 ? sheets : [{ name: "Sheet1", rows: [] }] };
}
