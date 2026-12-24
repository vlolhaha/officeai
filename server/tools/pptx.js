import fs from "node:fs/promises";
import { existsSync } from "node:fs";
import path from "node:path";
import PptxGenJS from "pptxgenjs";
import { sanitizeOut } from "./docx.js";
import { enhancePptx } from "./pptx-enhance.js";

const W = 13.33, H = 7.5;

const THEMES = {
  dark: {
    bg: "0F1115", panel: "171A21", panel2: "1E232D", line: "2A2F3A",
    accent: "4F8CFF", accent2: "34D399", accent3: "FBBF24",
    text: "F3F4F6", muted: "9CA3AF", onAccent: "FFFFFF",
  },
  light: {
    bg: "F8FAFC", panel: "FFFFFF", panel2: "F1F5F9", line: "E2E8F0",
    accent: "2563EB", accent2: "059669", accent3: "D97706",
    text: "0F172A", muted: "64748B", onAccent: "FFFFFF",
  },
};

// per-kind default choreography (global/per-slide config merges over this)
const KIND_ANIM = {
  title:    { preset: "zoom", trigger: "auto", stagger: 500, duration: 700 },
  section:  { preset: "fly", direction: "bottom", trigger: "auto", stagger: 400, duration: 600 },
  bullets:  { preset: "fade", trigger: "auto", stagger: 350, duration: 500 },
  agenda:   { preset: "wipe", direction: "left", trigger: "auto", stagger: 300, duration: 500 },
  twoColumn:{ preset: "fade", trigger: "auto", stagger: 450, duration: 550 },
  table:    { preset: "fade", trigger: "auto", stagger: 400, duration: 550 },
  text:     { preset: "fade", trigger: "auto", stagger: 400, duration: 550 },
  process:  { preset: "wipe", direction: "left", trigger: "auto", stagger: 350, duration: 550 },
  kpi:      { preset: "zoom", trigger: "auto", stagger: 500, duration: 650 },
  quote:    { preset: "fly", direction: "left", trigger: "auto", stagger: 450, duration: 600 },
  timeline: { preset: "wipe", direction: "left", trigger: "auto", stagger: 400, duration: 550 },
  compare:  { preset: "fade", trigger: "auto", stagger: 450, duration: 550 },
  chart:    { preset: "fade", trigger: "auto", stagger: 400, duration: 550 },
  image:    { preset: "fade", trigger: "auto", stagger: 450, duration: 600 },
};

const CHART_KINDS = ["bar", "line", "pie", "doughnut", "area"];

const str = (v, max) => String(v ?? "").slice(0, max);
const clampNum = (v, lo, hi, dflt) => {
  const n = Number(v);
  return Number.isFinite(n) ? Math.min(hi, Math.max(lo, n)) : dflt;
};

/**
 * One slide: wraps pptxgenjs slide, assigns deterministic cNvPr ids in
 * creation order, records which shapes are animation targets and their beat.
 */
class SlideCtx {
  constructor(pptx, theme, kind, animConf, workspace) {
    this.pptx = pptx;
    this.theme = theme;
    this.kind = kind;
    this.animConf = animConf;
    this.workspace = workspace || "";
    this.s = pptx.addSlide();
    this.s.background = { color: theme.bg };
    this.nextId = 2; // id 1 = spTree group root
    this.anim = [];
  }

  _take(animCfg, hasText, extra) {
    const id = this.nextId++;
    if (animCfg) {
      const entry = { id, text: hasText };
      if (animCfg !== true) {
        if (animCfg.preset) entry.preset = animCfg.preset;
        if (animCfg.direction != null) entry.direction = animCfg.direction;
        if (animCfg.wave != null) entry.wave = animCfg.wave;
        if (animCfg.effectClass) entry.effectClass = animCfg.effectClass;
        if (animCfg.paras != null) entry.paras = animCfg.paras;
        if (animCfg.chartBuild) entry.chartBuild = animCfg.chartBuild;
      }
      if (extra) Object.assign(entry, extra);
      this.anim.push(entry);
    }
    return id;
  }

  shape(type, opts, animCfg) {
    this.s.addShape(type, opts);
    return this._take(animCfg, false);
  }

  text(t, opts, animCfg) {
    this.s.addText(t, opts);
    // auto paragraph count: pptxgenjs opens a new <a:p> after each breakLine run
    let paras;
    if (Array.isArray(t)) {
      paras = t.filter((r) => r && typeof r === "object" && r.options && r.options.breakLine).length;
      const last = t[t.length - 1];
      const lastBreaks = last && last.options && last.options.breakLine;
      if (last && last.text && !lastBreaks) paras += 1;
      if (paras < 1) paras = undefined;
    }
    return this._take(animCfg, true, paras && paras > 1 ? { paras } : null);
  }

  table(rows, opts, animCfg) {
    this.s.addTable(rows, opts);
    return this._take(animCfg, true);
  }

  chart(type, data, opts, animCfg) {
    // compute build info BEFORE addChart — pptxgenjs mutates data (nests labels)
    let chartBuild;
    if (animCfg && animCfg !== true && animCfg.chartBuild) {
      chartBuild = animCfg.chartBuild;
    } else if (Array.isArray(data) && data.length) {
      const first = data[0] || {};
      const labels = Array.isArray(first.labels) ? first.labels : [];
      const innerLabels = Array.isArray(labels[0]) ? labels[0] : labels; // pptxgenjs may nest
      const labelCount = innerLabels.length;
      const seriesCount = data.length;
      if (labelCount > 1) chartBuild = { mode: "category", steps: labelCount };
      else if (seriesCount > 1) chartBuild = { mode: "series", steps: seriesCount };
    }
    this.s.addChart(type, data, opts);
    return this._take(animCfg, true, chartBuild ? { chartBuild } : null);
  }

  // image: accepts { data: base64 } or { path: workspace-relative file }
  image(src, opts, animCfg) {
    if (!src || typeof src !== "object") return this.nextId++;
    const id = this.nextId++;
    let ok = false;
    try {
      if (src.data) {
        this.s.addImage({ data: src.data, ...opts });
        ok = true;
      } else if (src.path) {
        // pptxgenjs reads path lazily at write() — resolve + validate now
        const abs = path.isAbsolute(src.path) ? src.path : path.join(this.workspace, src.path);
        if (existsSync(abs)) {
          this.s.addImage({ path: abs, ...opts });
          ok = true;
        }
      }
    } catch {
      ok = false;
    }
    if (ok && animCfg) {
      const entry = { id, text: false };
      if (animCfg !== true) {
        if (animCfg.preset) entry.preset = animCfg.preset;
        if (animCfg.direction != null) entry.direction = animCfg.direction;
        if (animCfg.wave != null) entry.wave = animCfg.wave;
        if (animCfg.effectClass) entry.effectClass = animCfg.effectClass;
      }
      this.anim.push(entry);
    }
    return id;
  }

  notes(n) {
    if (n) this.s.addNotes(str(n, 4000));
  }

  // shared chrome: footer accent + slide number (decor, never animated)
  chrome(index) {
    const t = this.theme;
    this.shape(this.pptx.ShapeType.rect, { x: 0, y: H - 0.1, w: W, h: 0.1, fill: { color: t.accent } }, false);
    this.text(String(index), { x: W - 0.85, y: H - 0.5, w: 0.5, h: 0.3, fontSize: 10, color: t.muted, align: "right", fontFace: "Arial" }, false);
  }
}

function headerBar(ctx, title, wave = 0) {
  const t = ctx.theme;
  ctx.shape(ctx.pptx.ShapeType.rect, { x: 0.6, y: 0.55, w: 0.14, h: 0.55, fill: { color: t.accent } }, false);
  ctx.text(str(title, 200), { x: 0.95, y: 0.38, w: W - 1.7, h: 0.9, fontSize: 29, bold: true, color: t.text, fontFace: "Arial", valign: "middle" }, { preset: "wipe", direction: "left", wave });
}

// ---------- slide kinds ----------

function buildTitle(ctx, sl, deck) {
  const t = ctx.theme, p = ctx.pptx;
  ctx.shape(p.ShapeType.rect, { x: 0, y: 0, w: 0.35, h: H, fill: { color: t.accent } }, false);
  ctx.shape(p.ShapeType.ellipse, { x: W - 3.4, y: -1.6, w: 4.6, h: 4.6, fill: { color: t.bg, transparency: 100 }, line: { color: t.accent, width: 1.5, transparency: 40 } }, false);
  ctx.shape(p.ShapeType.ellipse, { x: W - 2.2, y: -0.5, w: 2.2, h: 2.2, fill: { color: t.accent, transparency: 88 } }, false);
  ctx.shape(p.ShapeType.star5, { x: W - 1.5, y: 1.5, w: 0.55, h: 0.55, fill: { color: t.accent3, transparency: 20 } }, false);
  ctx.shape(p.ShapeType.star4, { x: 1.1, y: H - 1.9, w: 0.4, h: 0.4, fill: { color: t.accent2, transparency: 30 } }, false);

  ctx.text(str(sl.title || deck.title || "Presentation", 200),
    { x: 1.0, y: 2.3, w: W - 3.4, h: 1.5, fontSize: 46, bold: true, color: t.text, fontFace: "Arial" },
    { wave: 0 });
  if (sl.subtitle || deck.subtitle) {
    ctx.text(str(sl.subtitle || deck.subtitle, 300),
      { x: 1.0, y: 3.95, w: W - 3.6, h: 0.9, fontSize: 20, color: t.muted, fontFace: "Arial" },
      { preset: "fade", wave: 1 });
  }
  ctx.shape(p.ShapeType.rect, { x: 1.0, y: 3.7, w: 1.6, h: 0.06, fill: { color: t.accent2 } }, { wave: 1 });
}

function buildSection(ctx, sl, idx) {
  const t = ctx.theme, p = ctx.pptx;
  const num = str(sl.number || String(idx + 1).padStart(2, "0"), 6);
  ctx.shape(p.ShapeType.rect, { x: 0, y: 0, w: W, h: H, fill: { color: t.panel } }, false);
  ctx.shape(p.ShapeType.diagStripe, { x: W - 4.5, y: 0, w: 4.5, h: H, fill: { color: t.bg } }, false);
  ctx.text(num, { x: 0.9, y: 1.7, w: 3.6, h: 2.4, fontSize: 110, bold: true, color: t.accent, fontFace: "Arial" }, { wave: 0 });
  ctx.shape(p.ShapeType.rect, { x: 1.05, y: 4.2, w: 2.2, h: 0.08, fill: { color: t.accent2 } }, { preset: "wipe", direction: "left", wave: 1 });
  ctx.text(str(sl.title || "Section", 200), { x: 0.95, y: 4.5, w: W - 2.4, h: 1.2, fontSize: 40, bold: true, color: t.text, fontFace: "Arial" }, { wave: 1 });
  if (sl.subtitle) ctx.text(str(sl.subtitle, 300), { x: 1.0, y: 5.6, w: W - 2.6, h: 0.7, fontSize: 17, color: t.muted, fontFace: "Arial" }, { preset: "fade", wave: 2 });
}

function buildBullets(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Key points");
  const items = (sl.bullets || []).map((b) => str(b, 300)).slice(0, 12);

  if (items.length > 6) {
    const runs = items.map((b, i) => ({ text: "•  " + b, options: { breakLine: true, paraSpaceAfter: 10 } }));
    ctx.shape(p.ShapeType.roundRect, { x: 0.8, y: 1.6, w: W - 1.6, h: H - 2.5, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.1 }, false);
    ctx.text(runs, { x: 1.15, y: 1.9, w: W - 2.3, h: H - 3.1, fontSize: 17, color: t.text, fontFace: "Arial", valign: "top", lineSpacingMultiple: 1.15 }, { wave: 1 });
    return;
  }

  const n = Math.max(items.length, 1);
  const y0 = 1.75;
  const rowH = Math.min(0.92, (H - y0 - 0.75) / n);
  ctx.shape(p.ShapeType.roundRect, { x: 0.8, y: y0 - 0.15, w: W - 1.6, h: rowH * n + 0.3, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.1 }, false);

  items.forEach((b, i) => {
    const y = y0 + i * rowH;
    ctx.text(String(i + 1),
      { shape: p.ShapeType.ellipse, x: 1.1, y: y + (rowH - 0.52) / 2, w: 0.52, h: 0.52, fill: { color: t.accent }, fontSize: 16, bold: true, color: t.onAccent, align: "center", valign: "middle", margin: 0, fontFace: "Arial" },
      { wave: i + 1 });
    ctx.text(b,
      { x: 1.9, y, w: W - 3.1, h: rowH, fontSize: 17, color: t.text, fontFace: "Arial", valign: "middle" },
      { wave: i + 1 });
    if (i < n - 1) {
      ctx.shape(p.ShapeType.rect, { x: 1.9, y: y + rowH - 0.01, w: W - 3.4, h: 0.014, fill: { color: t.line } }, false);
    }
  });
}

function buildAgenda(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Agenda");
  const items = (sl.bullets || sl.items || []).map((b) => str(b, 200)).slice(0, 8);
  const y0 = 1.8;
  const rowH = Math.min(1.0, (H - y0 - 0.7) / Math.max(items.length, 1));
  items.forEach((b, i) => {
    const y = y0 + i * rowH;
    ctx.text(String(i + 1).padStart(2, "0"),
      { x: 1.0, y, w: 1.1, h: rowH * 0.8, fontSize: 30, bold: true, color: t.accent, fontFace: "Arial", valign: "middle" },
      { wave: i });
    ctx.text(b, { x: 2.3, y, w: W - 3.4, h: rowH * 0.8, fontSize: 19, color: t.text, fontFace: "Arial", valign: "middle" }, { wave: i });
    ctx.shape(p.ShapeType.rect, { x: 2.3, y: y + rowH * 0.82, w: W - 3.6, h: 0.014, fill: { color: t.line } }, false);
  });
}

function buildTwoColumn(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Comparison");
  const col = (obj, x, accent, flyDir) => {
    ctx.shape(p.ShapeType.roundRect, { x, y: 1.7, w: 5.5, h: H - 2.6, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.1 }, { preset: "fly", direction: flyDir, wave: 0 });
    ctx.shape(p.ShapeType.rect, { x: x + 0.001, y: 1.7, w: 5.498, h: 0.5, fill: { color: accent } }, { preset: "fly", direction: flyDir, wave: 0 });
    ctx.text(str((obj && obj.heading) || "", 120),
      { x: x + 0.3, y: 1.72, w: 4.9, h: 0.46, fontSize: 16, bold: true, color: t.onAccent, fontFace: "Arial", valign: "middle" },
      { preset: "fly", direction: flyDir, wave: 0 });
    const items = ((obj && obj.bullets) || []).map((b) => str(b, 240)).slice(0, 8);
    const runs = items.length
      ? items.map((b) => ({ text: "•  " + b, options: { breakLine: true, paraSpaceAfter: 9 } }))
      : [{ text: "", options: {} }];
    ctx.text(runs,
      { x: x + 0.35, y: 2.45, w: 4.85, h: H - 3.6, fontSize: 15.5, color: t.text, fontFace: "Arial", valign: "top" },
      { preset: "fly", direction: flyDir, wave: 0 });
  };
  col(sl.left || {}, 0.7, t.accent, "left");
  col(sl.right || {}, 7.13, t.accent2, "right");
  ctx.shape(p.ShapeType.rect, { x: 6.66, y: 2.1, w: 0.03, h: H - 3.4, fill: { color: t.line } }, false);
  ctx.text("VS", { shape: p.ShapeType.diamond, x: 6.28, y: 3.55, w: 0.8, h: 0.8, fill: { color: t.accent3 }, fontSize: 13, bold: true, color: "111827", align: "center", valign: "middle", margin: 0, fontFace: "Arial" }, { preset: "zoom", wave: 1 });
}

function buildTable(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Data");
  const headers = (sl.headers || []).map((h) => str(h, 80));
  const rows = (sl.rows || []).map((r) => (Array.isArray(r) ? r : [r]).map((c) => str(c, 200))).slice(0, 40);
  if (!headers.length && !rows.length) {
    ctx.text("No data", { x: 1, y: 3, w: 6, h: 0.6, fontSize: 18, color: t.muted, fontFace: "Arial" }, { wave: 1 });
    return;
  }
  const colCount = Math.max(headers.length, ...rows.map((r) => r.length), 1);
  const tableRows = [];
  if (headers.length) {
    tableRows.push(headers.map((h) => ({ text: h, options: { bold: true, color: t.onAccent, fill: { color: "1F2937" }, fontSize: 14 } })));
  }
  for (const r of rows) {
    const line = [];
    for (let i = 0; i < colCount; i++) line.push({ text: r[i] ?? "", options: { color: t.text, fontSize: 13.5 } });
    tableRows.push(line);
  }
  ctx.table(tableRows, {
    x: 0.8, y: 1.7, w: W - 1.6,
    colW: Array.from({ length: colCount }, () => (W - 1.6) / colCount),
    border: { type: "solid", pt: 0.75, color: t.line },
    fill: { color: t.panel },
    autoPage: false,
    fontFace: "Arial",
  }, { wave: 1 });
}

function buildText(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Notes");
  ctx.shape(p.ShapeType.roundRect, { x: 0.8, y: 1.7, w: W - 1.6, h: H - 2.6, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.1 }, false);
  ctx.text(str(sl.body || (sl.bullets || []).join("\n"), 4000),
    { x: 1.2, y: 2.0, w: W - 2.4, h: H - 3.2, fontSize: 17, color: t.text, fontFace: "Arial", valign: "top", lineSpacingMultiple: 1.2 },
    { wave: 1 });
}

function buildProcess(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Process");
  const steps = (sl.steps || sl.bullets || []).slice(0, 7);
  const n = Math.max(steps.length, 1);
  const total = W - 1.6;
  const overlap = 0.22;
  const w = (total + overlap * (n - 1)) / n;
  const y = 2.7, h = 1.5;
  steps.forEach((raw, i) => {
    const obj = raw && typeof raw === "object" ? raw : null;
    const label = obj ? str(obj.label || obj.title || "", 60) : String(raw ?? "");
    const desc = obj && (obj.text || obj.desc) ? str(obj.text || obj.desc, 160) : "";
    const x = 0.8 + i * (w - overlap);
    ctx.text(label,
      { shape: p.ShapeType.chevron, x, y, w, h, fill: { color: t.accent, transparency: i * 10 }, fontSize: 15, bold: true, color: t.onAccent, align: "center", valign: "middle", margin: 6, fontFace: "Arial" },
      { wave: i });
    if (desc) {
      ctx.text(desc, { x: x + 0.3, y: y + h + 0.35, w: w - 0.4, h: 1.1, fontSize: 12.5, color: t.muted, fontFace: "Arial", align: "center", valign: "top" }, { wave: i });
    }
  });
}

function buildKpi(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Metrics");
  const cards = (sl.cards || sl.kpis || []).filter((c) => c && typeof c === "object").slice(0, 4);
  const n = Math.max(cards.length, 1);
  const gap = 0.4;
  const cw = (W - 1.6 - gap * (n - 1)) / n;
  const y = 2.2, h = 3.0;
  cards.forEach((c, i) => {
    const x = 0.8 + i * (cw + gap);
    const value = str(c.value ?? c.big ?? "", 24);
    const label = str(c.label ?? c.title ?? "", 60);
    const delta = str(c.delta ?? "", 24);
    const color = c.color === "green" ? t.accent2 : c.color === "amber" ? t.accent3 : t.accent;
    ctx.shape(p.ShapeType.roundRect, { x, y, w: cw, h, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.12 }, { wave: i });
    ctx.shape(p.ShapeType.rect, { x: x + 0.25, y: y + 0.3, w: 0.7, h: 0.09, fill: { color } }, { wave: i });
    ctx.text([
      { text: value, options: { fontSize: 44, bold: true, color, breakLine: true, paraSpaceAfter: 6 } },
      { text: label, options: { fontSize: 15, color: t.muted } },
    ], { x: x + 0.25, y: y + 0.6, w: cw - 0.5, h: 1.7, fontFace: "Arial", valign: "top" }, { wave: i });
    if (delta) {
      ctx.text(delta, { x: x + 0.25, y: y + h - 0.7, w: cw - 0.5, h: 0.5, fontSize: 14, bold: true, color: t.accent2, fontFace: "Arial", valign: "middle" }, { wave: i });
      ctx.shape(p.ShapeType.upArrow, { x: x + cw - 0.75, y: y + h - 0.68, w: 0.34, h: 0.44, fill: { color: t.accent2 } }, { wave: i });
    }
  });
}

function buildQuote(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  ctx.shape(p.ShapeType.rect, { x: 0, y: 0, w: 0.35, h: H, fill: { color: t.accent3 } }, false);
  ctx.text("\u201C", { x: 0.9, y: 0.7, w: 2, h: 2, fontSize: 130, bold: true, color: t.accent, fontFace: "Georgia" }, { preset: "zoom", wave: 0 });
  ctx.shape(p.ShapeType.roundRect, { x: 1.6, y: 2.3, w: W - 3.2, h: 3.0, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.12 }, { wave: 1 });
  ctx.text(str(sl.quote || sl.body || "", 1200),
    { x: 2.1, y: 2.6, w: W - 4.2, h: 2.0, fontSize: 24, italic: true, color: t.text, fontFace: "Georgia", valign: "middle" },
    { wave: 1 });
  if (sl.attribution || sl.author) {
    ctx.shape(p.ShapeType.rect, { x: 2.1, y: 4.75, w: 0.5, h: 0.05, fill: { color: t.accent2 } }, { wave: 2 });
    ctx.text("\u2014 " + str(sl.attribution || sl.author, 120),
      { x: 2.75, y: 4.55, w: W - 5.2, h: 0.5, fontSize: 15, color: t.muted, fontFace: "Arial", valign: "middle" },
      { wave: 2 });
  }
}

function buildTimeline(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Timeline");
  const items = (sl.items || sl.bullets || sl.steps || []).slice(0, 6);
  const n = Math.max(items.length, 1);
  const x0 = 1.2, x1 = W - 1.2;
  const yLine = 4.0;
  ctx.shape(p.ShapeType.rect, { x: x0, y: yLine - 0.03, w: x1 - x0, h: 0.06, fill: { color: t.line } }, { preset: "wipe", direction: "left", wave: 0 });
  items.forEach((raw, i) => {
    const item = raw && typeof raw === "object" ? raw : { label: String(raw ?? "") };
    const cx = n === 1 ? (x0 + x1) / 2 : x0 + (i * (x1 - x0)) / (n - 1);
    const above = i % 2 === 0;
    ctx.shape(p.ShapeType.ellipse, { x: cx - 0.17, y: yLine - 0.17, w: 0.34, h: 0.34, fill: { color: t.accent }, line: { color: t.bg, width: 2 } }, { wave: i + 1 });
    const labelY = above ? yLine - 1.5 : yLine + 0.5;
    const dateY = above ? yLine - 0.65 : yLine + 1.35;
    ctx.text(str(item.date || item.time || "", 40),
      { x: cx - 1.1, y: dateY, w: 2.2, h: 0.4, fontSize: 13, bold: true, color: t.accent2, align: "center", fontFace: "Arial" },
      { wave: i + 1 });
    ctx.text(str(item.label || item.title || item.text || "", 140),
      { x: cx - 1.15, y: labelY, w: 2.3, h: 0.9, fontSize: 14.5, color: t.text, align: "center", fontFace: "Arial", valign: above ? "bottom" : "top" },
      { wave: i + 1 });
  });
}

function buildCompare(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Versus");
  const side = (obj, x, accent, flyDir) => {
    const heading = str((obj && obj.heading) || (obj && obj.title) || "", 80);
    const items = ((obj && obj.bullets) || []).map((b) => str(b, 200)).slice(0, 7);
    const runs = [{ text: heading, options: { fontSize: 20, bold: true, color: accent, breakLine: true, paraSpaceAfter: 12 } }];
    for (const b of items) runs.push({ text: "•  " + b, options: { fontSize: 15.5, color: t.text, breakLine: true, paraSpaceAfter: 8 } });
    ctx.text(runs,
      { shape: p.ShapeType.roundRect, x, y: 1.75, w: 5.3, h: H - 2.7, fill: { color: t.panel }, line: { color: accent, width: 1.25 }, rectRadius: 0.12, margin: 18, valign: "top", fontFace: "Arial" },
      { preset: "fly", direction: flyDir, wave: 0 });
  };
  side(sl.left || {}, 0.7, t.accent, "left");
  side(sl.right || {}, 7.33, t.accent2, "right");
  ctx.text("VS",
    { shape: p.ShapeType.diamond, x: 6.16, y: 3.35, w: 1.0, h: 1.0, fill: { color: t.accent3 }, fontSize: 16, bold: true, color: "111827", align: "center", valign: "middle", margin: 0, fontFace: "Arial" },
    { preset: "zoom", wave: 1 });
}

function buildChart(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  headerBar(ctx, sl.title || "Chart");
  const kind = CHART_KINDS.includes(String(sl.chart)) ? sl.chart : "bar";
  const series = (sl.series || []).filter((s) => s && typeof s === "object").slice(0, 6).map((s) => ({
    name: str(s.name || "Series", 60),
    labels: (s.labels || []).map((l) => str(l, 40)).slice(0, 30),
    values: (s.values || []).map((v) => Number(v) || 0).slice(0, 30),
  }));
  if (!series.length || !series[0].labels.length) {
    ctx.text("No series data", { x: 1, y: 3, w: 6, h: 0.6, fontSize: 18, color: t.muted, fontFace: "Arial" }, { wave: 1 });
    return;
  }
  const colors = [t.accent, t.accent2, t.accent3, "A78BFA", "F472B6", "38BDF8"];
  const opts = {
    x: 0.9, y: 1.7, w: W - 1.8, h: H - 2.7,
    showLegend: series.length > 1 || kind === "pie" || kind === "doughnut",
    legendPos: "b", legendColor: t.muted, legendFontSize: 12,
    chartColors: colors,
    catAxisLabelColor: t.muted, catAxisLabelFontSize: 11,
    valAxisLabelColor: t.muted, valAxisLabelFontSize: 11,
    valGridLine: { color: t.line, size: 0.5 },
    catGridLine: "none",
    showValue: kind === "pie" || kind === "doughnut" ? false : false,
    dataLabelColor: t.text,
    fontFace: "Arial",
  };
  ctx.chart(p.ChartType[kind], series, opts, { wave: 1 });
}

function buildImage(ctx, sl) {
  const t = ctx.theme, p = ctx.pptx;
  const src = sl.image && typeof sl.image === "object" ? sl.image : null;
  const hasImg = src && (src.data || src.path);

  if (!hasImg) {
    headerBar(ctx, sl.title || "Image");
    ctx.shape(p.ShapeType.roundRect, { x: 0.8, y: 1.7, w: W - 1.6, h: H - 2.6, fill: { color: t.panel2 }, line: { color: t.line, width: 1, dashType: "dash" }, rectRadius: 0.1 }, false);
    ctx.text("No image source", { x: 1, y: 3.9, w: W - 2, h: 0.6, fontSize: 17, color: t.muted, align: "center", fontFace: "Arial" }, { wave: 1 });
    return;
  }

  const caption = str(sl.caption || sl.subtitle || "", 300);
  const heading = str(sl.title || "", 200);

  if (sl.fullBleed || (!caption && !heading)) {
    // full-bleed image, chrome still on top
    ctx.image(src, { x: 0, y: 0, w: W, h: H, sizing: { type: "cover", w: W, h: H } }, { preset: "fade", wave: 0 });
    if (heading) {
      ctx.shape(p.ShapeType.rect, { x: 0, y: H - 1.6, w: W, h: 1.6, fill: { color: "000000", transparency: 40 } }, false);
      ctx.text(heading, { x: 0.8, y: H - 1.35, w: W - 1.6, h: 0.7, fontSize: 30, bold: true, color: "FFFFFF", fontFace: "Arial" }, { preset: "fade", wave: 1 });
      if (caption) ctx.text(caption, { x: 0.8, y: H - 0.7, w: W - 1.6, h: 0.45, fontSize: 15, color: "E5E7EB", fontFace: "Arial" }, { preset: "fade", wave: 1 });
    }
    return;
  }

  headerBar(ctx, heading || "Image");
  const imgH = caption ? H - 3.0 : H - 2.6;
  ctx.shape(p.ShapeType.roundRect, { x: 0.8, y: 1.7, w: W - 1.6, h: imgH + 0.2, fill: { color: t.panel }, line: { color: t.line, width: 1 }, rectRadius: 0.1 }, false);
  ctx.image(src, { x: 1.0, y: 1.8, w: W - 2.0, h: imgH, sizing: { type: "contain", w: W - 2.0, h: imgH } }, { preset: "fade", wave: 1 });
  if (caption) {
    ctx.text(caption, { x: 1.0, y: 1.8 + imgH + 0.25, w: W - 2.0, h: 0.5, fontSize: 14, color: t.muted, align: "center", fontFace: "Arial", valign: "middle" }, { preset: "fade", wave: 2 });
  }
}

const BUILDERS = {
  title: buildTitle, section: buildSection, bullets: buildBullets, agenda: buildAgenda,
  twoColumn: buildTwoColumn, table: buildTable, text: buildText, process: buildProcess,
  kpi: buildKpi, quote: buildQuote, timeline: buildTimeline, compare: buildCompare,
  chart: buildChart, image: buildImage,
};

/**
 * spec: { out, title, subtitle, author, theme, transition, animation, slides: [...] }
 * Each slide: kind + kind-specific fields + optional transition/animation override.
 */
export async function buildPptx(spec, workspace) {
  if (!spec || typeof spec !== "object") throw new Error("invalid spec");
  const slidesSpec = (Array.isArray(spec.slides) ? spec.slides : []).slice(0, 60);
  if (!slidesSpec.length) throw new Error("slides array is empty");

  const themeName = spec.theme === "light" ? "light" : "dark";
  const theme = THEMES[themeName];
  const deck = { title: str(spec.title, 200), subtitle: str(spec.subtitle, 300) };

  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  pptx.author = str(spec.author || "OfficeAI", 100);
  pptx.title = deck.title || "Presentation";
  pptx.theme = { headFontFace: "Arial", bodyFontFace: "Arial", lang: "en-US" };

  const globalAnim = spec.animation && typeof spec.animation === "object" ? spec.animation : {};
  const globalTrans = spec.transition;

  const slideMeta = [];

  for (let i = 0; i < slidesSpec.length; i++) {
    const sl = slidesSpec[i] || {};
    let kind = String(sl.kind || (i === 0 ? "title" : "bullets"));
    if (!BUILDERS[kind]) kind = "bullets";

    const animConf = {
      ...(KIND_ANIM[kind] || KIND_ANIM.bullets),
      ...globalAnim,
      ...(sl.animation && typeof sl.animation === "object" ? sl.animation : {}),
    };

    const ctx = new SlideCtx(pptx, theme, kind, animConf, workspace);
    BUILDERS[kind](ctx, sl, i);
    ctx.chrome(i + 1);
    ctx.notes(sl.note || sl.notes);

    const transition =
      sl.transition !== undefined ? sl.transition : globalTrans !== undefined ? globalTrans : "fade";

    slideMeta.push({ transition, animation: animConf, anim: ctx.anim });
  }

  const raw = await pptx.write({ outputType: "nodebuffer" });
  const buf = enhancePptx(raw, slideMeta);
  const out = sanitizeOut(spec.out, "presentation", ".pptx");
  const abs = path.join(workspace, out);
  await fs.writeFile(abs, buf);

  const animCount = slideMeta.reduce((a, m) => a + (m.anim ? m.anim.length : 0), 0);
  const transCount = slideMeta.filter((m) => {
    const t = typeof m.transition === "string" ? m.transition : (m.transition && m.transition.type) || "fade";
    return t !== "none";
  }).length;
  return { file: out, bytes: buf.length, slides: slidesSpec.length, animations: animCount, transitions: transCount };
}
