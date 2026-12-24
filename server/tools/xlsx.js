import fs from "node:fs/promises";
import path from "node:path";
import ExcelJS from "exceljs";
import { sanitizeOut } from "./docx.js";

/**
 * spec = {
 *   out: "budget.xlsx",
 *   sheets: [
 *     {
 *       name: "Sheet1",
 *       columns: [{ header: "Item", key: "item", width: 24 }, ...] | ["Item", ...],
 *       rows: [ [..], ... ] | [{..}, ...],
 *       formulas: { "C2": "=SUM(A2:B2)" },   // cell addr -> formula (applied after rows)
 *       freezeHeader: true,
 *       totalsRow: false
 *     }
 *   ]
 * }
 */
export async function buildXlsx(spec, workspace) {
  if (!spec || typeof spec !== "object") throw new Error("invalid spec");
  const sheets = Array.isArray(spec.sheets) ? spec.sheets : [];
  if (!sheets.length) throw new Error("sheets array is empty");

  const wb = new ExcelJS.Workbook();
  wb.creator = spec.author || "OfficeAI";

  for (const sh of sheets) {
    const name = String(sh.name || "Sheet").slice(0, 31) || "Sheet";
    const ws = wb.addWorksheet(name);

    const rawCols = sh.columns || [];
    const columns = rawCols.map((c) =>
      typeof c === "string"
        ? { header: c, key: c.toLowerCase().replace(/\s+/g, "_"), width: 18 }
        : { header: c.header ?? c.key ?? "", key: c.key ?? String(c.header ?? "").toLowerCase().replace(/\s+/g, "_"), width: c.width ?? 18 }
    );
    if (columns.length) ws.columns = columns;

    const rawRows = sh.rows || [];
    const usesObjects = rawRows.length && typeof rawRows[0] === "object" && !Array.isArray(rawRows[0]);
    for (const r of rawRows) {
      ws.addRow(usesObjects ? r : Array.isArray(r) ? r : [r]);
    }

    // explicit formulas: { "C2": "=SUM(A2:B2)" }
    for (const [addr, f] of Object.entries(sh.formulas || {})) {
      const cell = ws.getCell(addr);
      cell.value = { formula: String(f).replace(/^=/, "") };
    }

    if (columns.length) {
      const headerRow = ws.getRow(1);
      headerRow.eachCell((c) => {
        c.font = { bold: true, color: { argb: "FFFFFFFF" } };
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F2937" } };
        c.alignment = { vertical: "middle" };
      });
      headerRow.height = 22;
    }

    if (sh.freezeHeader !== false && columns.length) {
      ws.views = [{ state: "frozen", ySplit: 1 }];
    }

    if (sh.totalsRow && columns.length && rawRows.length) {
      const totalRow = ws.addRow([]);
      totalRow.getCell(1).value = "TOTAL";
      totalRow.getCell(1).font = { bold: true };
      for (let ci = 2; ci <= columns.length; ci++) {
        const L = ws.getColumn(ci).letter;
        totalRow.getCell(ci).value = { formula: `SUM(${L}2:${L}${rawRows.length + 1})` };
        totalRow.getCell(ci).font = { bold: true };
      }
    }

    if (columns.length) {
      ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: columns.length } };
    }
  }

  const out = sanitizeOut(spec.out, "workbook", ".xlsx");
  const abs = path.join(workspace, out);
  const buf = await wb.xlsx.writeBuffer();
  await fs.writeFile(abs, Buffer.from(buf));
  return { file: out, bytes: buf.length, sheets: sheets.length };
}
