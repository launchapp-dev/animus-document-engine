// xlsx renderer — a spec's sheets/columns/rows -> a real .xlsx workbook via
// exceljs. Column headers (when given) become a bold first row; data rows follow.
import ExcelJS from "exceljs";
import type { XlsxSpec } from "../spec.js";

export async function renderXlsx(spec: XlsxSpec): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = "animus-document-engine";
  if (spec.title) wb.title = spec.title;

  for (const sheet of spec.sheets) {
    const ws = wb.addWorksheet(sheet.name || "Sheet1");
    if (sheet.columns && sheet.columns.length > 0) {
      ws.columns = sheet.columns.map((col) => ({
        header: col.header,
        width: col.width ?? 16,
      }));
      // exceljs writes the headers into row 1 when `columns[].header` is set.
      ws.getRow(1).font = { bold: true };
    }
    for (const row of sheet.rows) {
      ws.addRow(row);
    }
  }

  const out = await wb.xlsx.writeBuffer();
  return Buffer.from(out);
}
