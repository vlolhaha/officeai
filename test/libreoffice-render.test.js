// Render every generated pptx through LibreOffice headless → PDF.
// If LibreOffice can parse + render it, the OOXML is structurally sound.
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";

const SRC = "/tmp/officeai-pptx-test"; // v1 suite output
const SRC2 = "/tmp/officeai-v2-smoke";  // v2 smoke output
const OUT = "/tmp/officeai-lo-render";
fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });

const files = [];
for (const dir of [SRC, SRC2]) {
  if (!fs.existsSync(dir)) continue;
  for (const f of fs.readdirSync(dir)) {
    if (f.endsWith(".pptx")) files.push(path.join(dir, f));
  }
}
if (!files.length) {
  console.error("no pptx files to render — run the other suites first");
  process.exit(1);
}

let fails = 0;
for (const f of files) {
  const base = path.basename(f, ".pptx");
  try {
    execFileSync("soffice", [
      "--headless", "--norestore", "--invisible",
      "--convert-to", "pdf",
      "--outdir", OUT,
      f,
    ], { timeout: 60000, stdio: "pipe" });
    const pdf = path.join(OUT, base + ".pdf");
    const ok = fs.existsSync(pdf) && fs.statSync(pdf).size > 1000;
    // count pages via pdfinfo if available
    let pages = "?";
    try {
      const info = execFileSync("pdfinfo", [pdf], { encoding: "utf8", stdio: "pipe" });
      pages = (info.match(/Pages:\s+(\d+)/) || [])[1] || "?";
    } catch {}
    if (ok) console.log(`  OK  ${base}.pptx -> ${pages} pages`);
    else { fails++; console.log(`  FAIL ${base}.pptx: pdf missing or empty`); }
  } catch (e) {
    fails++;
    console.log(`  FAIL ${base}.pptx: ${String(e.stderr || e.message).slice(0, 300)}`);
  }
}
if (fails) { console.error(`\n${fails} RENDER FAILURE(S)`); process.exit(1); }
console.log(`\nALL ${files.length} FILES RENDERED BY LIBREOFFICE`);
