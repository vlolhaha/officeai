import fs from "node:fs/promises";
import path from "node:path";
import { execFile } from "node:child_process";
import { resolveInWorkspace } from "../store.js";
import { buildDocx } from "./docx.js";
import { buildPptx } from "./pptx.js";
import { buildXlsx } from "./xlsx.js";

const MAX_READ = 60000;
const MAX_WRITE = 2000000;
const RUN_TIMEOUT = 45000;

function ok(content, files) {
  return { ok: true, content, files: files || [] };
}
function fail(err) {
  return { ok: false, content: "Error: " + (err.message || err), files: [] };
}

async function fsList(args, ctx) {
  const dir = resolveInWorkspace(ctx.workspace, args.path || ".");
  let entries;
  try {
    entries = await fs.readdir(dir, { withFileTypes: true });
  } catch (e) {
    throw new Error("cannot list " + (args.path || ".") + ": " + e.message);
  }
  const lines = [];
  for (const e of entries.sort((a, b) => a.name.localeCompare(b.name))) {
    if (e.isDirectory()) lines.push("[dir]  " + e.name + "/");
    else {
      const st = await fs.stat(path.join(dir, e.name));
      lines.push("[file] " + e.name + "  (" + st.size + " bytes)");
    }
  }
  return ok(lines.length ? lines.join("\n") : "(empty directory)");
}

async function fsRead(args, ctx) {
  if (!args.path) throw new Error("path is required");
  const abs = resolveInWorkspace(ctx.workspace, args.path);
  const st = await fs.stat(abs);
  if (st.isDirectory()) throw new Error(args.path + " is a directory, use fs_list");
  if (st.size > MAX_READ * 4) throw new Error("file too large (" + st.size + " bytes)");
  let text = await fs.readFile(abs, "utf8");
  const nul = text.indexOf("\0");
  if (nul !== -1) return ok("binary file, " + st.size + " bytes. Use run_command to inspect.");
  if (text.length > MAX_READ) text = text.slice(0, MAX_READ) + "\n... (truncated)";
  return ok(text);
}

async function fsWrite(args, ctx) {
  if (!args.path) throw new Error("path is required");
  if (typeof args.content !== "string") throw new Error("content must be a string");
  if (args.content.length > MAX_WRITE) throw new Error("content too large");
  const abs = resolveInWorkspace(ctx.workspace, args.path);
  await fs.mkdir(path.dirname(abs), { recursive: true });
  await fs.writeFile(abs, args.content, "utf8");
  return ok("wrote " + args.content.length + " bytes to " + args.path, [args.path]);
}

function runCommand(args, ctx) {
  if (!args.command) throw new Error("command is required");
  const cmd = String(args.command);
  return new Promise((resolve) => {
    execFile(
      "bash",
      ["-c", cmd],
      { cwd: ctx.workspace, timeout: RUN_TIMEOUT, maxBuffer: 4 * 1024 * 1024 },
      (err, stdout, stderr) => {
        let out = "";
        if (stdout) out += stdout;
        if (stderr) out += (out ? "\n--- stderr ---\n" : "") + stderr;
        if (err && err.killed) out += "\n(killed: exceeded " + RUN_TIMEOUT / 1000 + "s timeout)";
        if (!out.trim()) out = err ? "exit " + (err.code ?? 1) + " (no output)" : "(no output, exit 0)";
        if (out.length > 30000) out = out.slice(0, 30000) + "\n... (truncated)";
        resolve({ ok: !err || err.code === 0, content: out, files: [] });
      }
    );
  });
}

async function createDocxTool(args, ctx) {
  const r = await buildDocx(args, ctx.workspace);
  return ok("created " + r.file + " (" + r.bytes + " bytes)", [r.file]);
}

async function createPptxTool(args, ctx) {
  const r = await buildPptx(args, ctx.workspace);
  return ok(
    "created " + r.file + " (" + r.bytes + " bytes, " + r.slides + " slides, " + r.transitions + " transitions, " + r.animations + " entrance animations)",
    [r.file]
  );
}

async function createXlsxTool(args, ctx) {
  const r = await buildXlsx(args, ctx.workspace);
  return ok("created " + r.file + " (" + r.bytes + " bytes, " + r.sheets + " sheets)", [r.file]);
}

export const TOOLS = [
  {
    name: "fs_list",
    description: "List files and directories inside the session workspace.",
    parameters: {
      type: "object",
      properties: { path: { type: "string", description: "Relative path inside workspace. Default '.'" } },
      required: [],
    },
    handler: fsList,
  },
  {
    name: "fs_read",
    description: "Read a text file from the session workspace.",
    parameters: {
      type: "object",
      properties: { path: { type: "string", description: "Relative file path" } },
      required: ["path"],
    },
    handler: fsRead,
  },
  {
    name: "fs_write",
    description: "Write a text file into the session workspace (creates parent dirs).",
    parameters: {
      type: "object",
      properties: {
        path: { type: "string", description: "Relative file path" },
        content: { type: "string", description: "Full file content" },
      },
      required: ["path", "content"],
    },
    handler: fsWrite,
  },
  {
    name: "run_command",
    description:
      "Run a shell command inside the session workspace (bash). Use for processing data, converting files, python3/node one-liners. 45s timeout.",
    parameters: {
      type: "object",
      properties: { command: { type: "string", description: "bash command line" } },
      required: ["command"],
    },
    handler: runCommand,
  },
  {
    name: "create_docx",
    description:
      "Create a real Microsoft Word (.docx) file from a structured spec. Blocks: heading, p, bullets, numbered, table, pageBreak. Prefer this over fs_write for Word documents.",
    parameters: {
      type: "object",
      properties: {
        out: { type: "string", description: "Output filename, e.g. report.docx" },
        title: { type: "string" },
        author: { type: "string" },
        blocks: {
          type: "array",
          description: "Document blocks in order",
          items: {
            type: "object",
            properties: {
              type: { type: "string", enum: ["heading", "p", "bullets", "numbered", "table", "pageBreak"] },
              level: { type: "integer", description: "heading level 1-3" },
              text: { type: "string" },
              bold: { type: "boolean" },
              italic: { type: "boolean" },
              align: { type: "string", enum: ["left", "center", "right"] },
              items: { type: "array", items: { type: "string" } },
              headers: { type: "array", items: { type: "string" } },
              rows: { type: "array", items: { type: "array", items: {} } },
            },
            required: ["type"],
          },
        },
      },
      required: ["out", "blocks"],
    },
    handler: createDocxTool,
  },
  {
    name: "create_pptx",
    description:
      "Create a real Microsoft PowerPoint (.pptx) deck with shapes, entrance/exit/emphasis animations and slide transitions (full OOXML, plays natively in PowerPoint). Slide kinds: title, section, bullets, agenda, twoColumn, table, text, process, kpi, quote, timeline, compare, chart, image (embed PNG/JPG via {data: base64} or {path: workspace file}, with optional caption and fullBleed). Set theme dark|light, a deck-wide transition (classic: fade, push, wipe, split, cover, pull, cut, dissolve, zoom, blinds, checker, circle, comb, diamond, plus, strips, wedge, wheel, random, randomBar; modern: morph, flip, gallery, honeycomb, glitter, vortex, switch, shred, window, doors, cube, box, airplane, origami, fracture, ripple, pan, ferrisWheel, conveyor, rotate, clock, orb, doorway, shapes) and animation preset (entrance: fade, fly, wipe, zoom, split, blinds, checker, circle, diamond, plus, box, wheel, strips, dissolve, randombar, wedge, appear; exit: fadeout, flyout, wipeout, zoomout, boxout, circleout, disappear; emphasis: pulse, growshrink, grow, spin, teeter, transparency). Supports paragraph-by-paragraph text builds (each bullet line animates separately) and chart builds by category or series. Every content shape animates automatically.",
    parameters: {
      type: "object",
      properties: {
        out: { type: "string", description: "Output filename, e.g. deck.pptx" },
        title: { type: "string" },
        subtitle: { type: "string" },
        author: { type: "string" },
        theme: { type: "string", enum: ["dark", "light"] },
        transition: {
          description: "Deck-wide slide transition. String or {type, direction, duration(ms), spokes, option}",
          oneOf: [
            { type: "string" },
            {
              type: "object",
              properties: {
                type: { type: "string", enum: ["none", "fade", "push", "wipe", "split", "cover", "pull", "cut", "dissolve", "zoom", "blinds", "comb", "checker", "circle", "diamond", "plus", "strips", "wedge", "wheel", "random", "randomBar", "morph", "flip", "gallery", "honeycomb", "glitter", "vortex", "switch", "shred", "window", "doors", "cube", "box", "airplane", "origami", "fracture", "ripple", "pan", "ferrisWheel", "conveyor", "rotate", "clock", "orb", "doorway", "shapes"] },
                direction: { type: "string", description: "u/d/l/r for push+wipe; u/d/l/r/lu/ru/ld/rd for cover+pull; horz/vert for blinds/comb/checker/randomBar; in/out for zoom; vert-in/vert-out/horz-in/horz-out for split" },
                duration: { type: "integer", description: "ms, 100-3000" },
                spokes: { type: "integer", description: "for wheel: 1,2,3,4,8" },
                option: { type: "string", description: "morph option: byObject|byWord|byChar" },
              },
              required: ["type"],
            },
          ],
        },
        animation: {
          description: "Deck-wide entrance animation defaults, overridable per slide",
          type: "object",
          properties: {
            preset: { type: "string", enum: ["fade", "fly", "wipe", "zoom", "split", "blinds", "checker", "circle", "diamond", "plus", "box", "wheel", "strips", "dissolve", "randombar", "wedge", "appear", "fadeout", "flyout", "wipeout", "zoomout", "boxout", "circleout", "disappear", "pulse", "growshrink", "grow", "spin", "teeter", "transparency"] },
            direction: { type: "string", description: "top/bottom/left/right for fly+wipe; in/out for zoom/circle/etc; horz/vert for blinds/checker; vert-in etc for split" },
            trigger: { type: "string", enum: ["auto", "cascade", "click"] },
            stagger: { type: "integer", description: "ms between beats, 0-3000" },
            duration: { type: "integer", description: "effect duration ms, 100-3000" },
            effectClass: { type: "string", enum: ["entr", "exit", "emph"], description: "entr=entrance, exit=exit effect, emph=emphasis" },
          },
        },
        slides: {
          type: "array",
          items: {
            type: "object",
            properties: {
              kind: { type: "string", enum: ["title", "section", "bullets", "agenda", "twoColumn", "table", "text", "process", "kpi", "quote", "timeline", "compare", "chart", "image"] },
              title: { type: "string" },
              subtitle: { type: "string" },
              number: { type: "string", description: "section number badge, e.g. 01" },
              bullets: { type: "array", items: { type: "string" } },
              items: { type: "array", items: { type: "string" } },
              steps: { type: "array", description: "process/timeline steps: string or {label,date,text}" },
              cards: { type: "array", description: "kpi cards: {value,label,delta,color?}" },
              image: {
                description: "image source for kind=image: {data: base64} or {path: workspace-relative file}",
                type: "object",
                properties: {
                  data: { type: "string", description: "base64 data URI, e.g. data:image/png;base64,..." },
                  path: { type: "string", description: "workspace-relative file path" },
                },
              },
              caption: { type: "string", description: "image caption (kind=image)" },
              fullBleed: { type: "boolean", description: "image fills entire slide (kind=image)" },
              left: {
                type: "object",
                properties: {
                  heading: { type: "string" },
                  title: { type: "string" },
                  bullets: { type: "array", items: { type: "string" } },
                },
              },
              right: {
                type: "object",
                properties: {
                  heading: { type: "string" },
                  title: { type: "string" },
                  bullets: { type: "array", items: { type: "string" } },
                },
              },
              headers: { type: "array", items: { type: "string" } },
              rows: { type: "array", items: { type: "array", items: {} } },
              body: { type: "string" },
              quote: { type: "string" },
              attribution: { type: "string" },
              author: { type: "string" },
              chart: { type: "string", enum: ["bar", "line", "pie", "doughnut", "area"] },
              series: { type: "array", description: "chart series: {name, labels:[], values:[]}" },
              note: { type: "string", description: "Speaker notes" },
              transition: { description: "per-slide transition override (same shape as deck transition)", oneOf: [{ type: "string" }, { type: "object" }] },
              animation: {
                description: "per-slide animation override",
                type: "object",
                properties: {
                  preset: { type: "string", enum: ["fade", "fly", "wipe", "zoom", "split", "blinds", "checker", "circle", "diamond", "plus", "box", "wheel", "strips", "dissolve", "randombar", "wedge", "appear", "fadeout", "flyout", "wipeout", "zoomout", "boxout", "circleout", "disappear", "pulse", "growshrink", "grow", "spin", "teeter", "transparency"] },
                  direction: { type: "string", description: "top/bottom/left/right for fly+wipe; in/out for zoom/circle/etc; horz/vert for blinds/checker; vert-in etc for split" },
                  trigger: { type: "string", enum: ["auto", "cascade", "click"] },
                  stagger: { type: "integer", description: "ms between beats, 0-3000" },
                  duration: { type: "integer", description: "effect duration ms, 100-3000" },
                  effectClass: { type: "string", enum: ["entr", "exit", "emph"], description: "entr=entrance, exit=exit effect, emph=emphasis" },
                },
              },
            },
            required: ["kind", "title"],
          },
        },
      },
      required: ["out", "slides"],
    },
    handler: createPptxTool,
  },
  {
    name: "create_xlsx",
    description:
      "Create a real Microsoft Excel (.xlsx) workbook. columns: strings or {header,key,width}; rows: arrays or objects; formulas map cell->formula; totalsRow adds a SUM row. Prefer this over fs_write for spreadsheets.",
    parameters: {
      type: "object",
      properties: {
        out: { type: "string", description: "Output filename, e.g. budget.xlsx" },
        author: { type: "string" },
        sheets: {
          type: "array",
          items: {
            type: "object",
            properties: {
              name: { type: "string" },
              columns: { type: "array", items: {} },
              rows: { type: "array", items: {} },
              formulas: { type: "object", additionalProperties: { type: "string" } },
              freezeHeader: { type: "boolean" },
              totalsRow: { type: "boolean" },
            },
            required: ["name", "rows"],
          },
        },
      },
      required: ["out", "sheets"],
    },
    handler: createXlsxTool,
  },
];

export async function executeTool(name, args, ctx) {
  const t = TOOLS.find((x) => x.name === name);
  if (!t) return fail(new Error("unknown tool: " + name));
  try {
    return await t.handler(args || {}, ctx);
  } catch (e) {
    return fail(e);
  }
}
