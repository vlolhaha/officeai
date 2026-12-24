import fs from "node:fs/promises";
import path from "node:path";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  PageBreak,
} from "docx";

/**
 * spec = {
 *   out: "report.docx",
 *   title, author?,
 *   blocks: [
 *     { type: "heading", level: 1|2|3, text },
 *     { type: "p", text, bold?, italic?, align?: "left"|"center"|"right" },
 *     { type: "bullets", items: [string] },
 *     { type: "numbered", items: [string] },
 *     { type: "table", headers: [..], rows: [[..]] },
 *     { type: "pageBreak" },
 *   ]
 * }
 */
export async function buildDocx(spec, workspace) {
  if (!spec || typeof spec !== "object") throw new Error("invalid spec");
  const blocks = Array.isArray(spec.blocks) ? spec.blocks : [];
  if (!blocks.length) throw new Error("blocks array is empty");

  const children = [];

  if (spec.title) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.TITLE,
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: String(spec.title), bold: true })],
      })
    );
    children.push(new Paragraph({ text: "" }));
  }

  for (const b of blocks) {
    switch (b.type) {
      case "heading": {
        const lvl =
          b.level === 1 ? HeadingLevel.HEADING_1 : b.level === 3 ? HeadingLevel.HEADING_3 : HeadingLevel.HEADING_2;
        children.push(new Paragraph({ heading: lvl, text: String(b.text ?? "") }));
        break;
      }
      case "p":
        children.push(
          new Paragraph({
            spacing: { after: 160 },
            alignment:
              b.align === "center" ? AlignmentType.CENTER : b.align === "right" ? AlignmentType.RIGHT : undefined,
            children: [new TextRun({ text: String(b.text ?? ""), bold: !!b.bold, italics: !!b.italic })],
          })
        );
        break;
      case "bullets":
        for (const item of b.items || []) {
          children.push(
            new Paragraph({
              bullet: { level: b.level || 0 },
              spacing: { after: 80 },
              children: [new TextRun(String(item))],
            })
          );
        }
        break;
      case "numbered":
        for (const item of b.items || []) {
          children.push(
            new Paragraph({
              numbering: { reference: "office-numbering", level: 0 },
              spacing: { after: 80 },
              children: [new TextRun(String(item))],
            })
          );
        }
        break;
      case "table": {
        const headers = (b.headers || []).map(String);
        const rows = b.rows || [];
        const colCount = Math.max(headers.length, ...rows.map((r) => r.length), 1);
        const mk = (text, isHead) =>
          new TableCell({
            shading: isHead ? { fill: "1F2937" } : undefined,
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [
              new Paragraph({
                children: [new TextRun({ text: String(text ?? ""), bold: isHead, color: isHead ? "FFFFFF" : "111827" })],
              }),
            ],
          });
        const trows = [];
        if (headers.length) {
          trows.push(
            new TableRow({
              tableHeader: true,
              children: Array.from({ length: colCount }, (_, i) => mk(headers[i], true)),
            })
          );
        }
        for (const r of rows) {
          trows.push(
            new TableRow({ children: Array.from({ length: colCount }, (_, i) => mk(r[i], false)) })
          );
        }
        children.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 4, color: "D1D5DB" },
              bottom: { style: BorderStyle.SINGLE, size: 4, color: "D1D5DB" },
              left: { style: BorderStyle.SINGLE, size: 4, color: "D1D5DB" },
              right: { style: BorderStyle.SINGLE, size: 4, color: "D1D5DB" },
              insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "D1D5DB" },
              insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "D1D5DB" },
            },
            rows: trows,
          })
        );
        children.push(new Paragraph({ text: "" }));
        break;
      }
      case "pageBreak":
        children.push(new Paragraph({ children: [new PageBreak()] }));
        break;
      default:
        if (b.text) children.push(new Paragraph({ text: String(b.text) }));
    }
  }

  const doc = new Document({
    creator: spec.author || "OfficeAI",
    title: spec.title || "Document",
    numbering: {
      config: [{ reference: "office-numbering", levels: [{ level: 0, format: "decimal", text: "%1.", alignment: AlignmentType.LEFT }] }],
    },
    sections: [{ children }],
  });

  const buf = await Packer.toBuffer(doc);
  const out = sanitizeOut(spec.out, "document", ".docx");
  const abs = path.join(workspace, out);
  await fs.writeFile(abs, buf);
  return { file: out, bytes: buf.length };
}

export function sanitizeOut(name, fallbackBase, ext) {
  let n = String(name || `${fallbackBase}${ext}`).trim();
  n = n.replace(/[\\/]+/g, "_").replace(/\.\./g, "_");
  if (!n.toLowerCase().endsWith(ext)) n += ext;
  if (n === ext) n = fallbackBase + ext;
  return n;
}
