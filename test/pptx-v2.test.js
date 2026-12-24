// Coverage test for the pptx v2 builder: modern transitions emitted as
// mc:AlternateContent (p14/p15/p159 namespaces with mc:Fallback to fade),
// exit/emphasis effect classes, paragraph builds, chart builds, hostile
// inputs on the new fields, and the v1 mega-deck regression.
// Verifies: zip XML well-formedness, namespaced choice elements + fade
// fallback, presetClass/presetID in timing, pRg/bldP/bldLst build lists,
// spid/cTn invariants, and reopening every deck with python-pptx.
import { buildPptx } from "../server/tools/pptx.js";
import { transitionXml, timingXml } from "../server/tools/pptx-enhance.js";
import AdmZip from "adm-zip";
import { XMLValidator } from "fast-xml-parser";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";

const WS = "/tmp/officeai-pptx-v2-test";
fs.rmSync(WS, { recursive: true, force: true });
fs.mkdirSync(WS, { recursive: true });

let failures = 0;
const check = (cond, msg) => {
  if (!cond) {
    failures += 1;
    console.error("  FAIL: " + msg);
  }
};

const FILES = []; // every deck gets reopened with python-pptx at the end

// ---- modern transitions: 24 types with their OOXML extension namespace ----
const MODERN = [
  "morph",
  "flip", "gallery", "honeycomb", "glitter", "vortex", "switch", "shred",
  "window", "doors", "cube", "box", "airplane", "origami", "fracture", "ripple",
  "pan", "ferrisWheel", "conveyor", "rotate", "clock", "orb", "doorway", "shapes",
];
const MODERN_NS = {
  morph: "p159",
  flip: "p14", gallery: "p14", honeycomb: "p14", glitter: "p14", vortex: "p14",
  switch: "p14", shred: "p14", window: "p14", doors: "p14", cube: "p14",
  box: "p14", airplane: "p14", origami: "p14", fracture: "p14", ripple: "p14",
  pan: "p15", ferrisWheel: "p15", conveyor: "p15", rotate: "p15", clock: "p15",
  orb: "p15", doorway: "p15", shapes: "p15",
};

// exit presets: [preset, presetID]
const EXIT_PRESETS = [
  ["fadeout", 10],
  ["flyout", 2],
  ["wipeout", 22],
  ["zoomout", 23],
  ["boxout", 4],
  ["circleout", 6],
  ["disappear", 1],
];

// emphasis presets: [preset, presetID, required behavior element]
const EMPH_PRESETS = [
  ["pulse", 6, "animScale"],
  ["growshrink", 13, "animScale"],
  ["grow", 13, "animScale"],
  ["spin", 8, "animRot"],
  ["teeter", 23, "animRot"],
  ["transparency", 51, "animEffect"],
];

// classic entrance presets (v1 regression)
const ALL_PRESETS = [
  "fade", "fly", "wipe", "zoom", "split", "blinds", "checker", "circle", "diamond",
  "plus", "box", "wheel", "strips", "dissolve", "randombar", "wedge", "appear",
];
const PRESET_IDS = {
  appear: 1, fade: 10, fly: 2, wipe: 22, zoom: 23, split: 16, blinds: 3,
  checker: 5, circle: 6, diamond: 8, plus: 13, box: 4, wheel: 21, strips: 18,
  dissolve: 9, randombar: 14, wedge: 20,
};

function verifyZip(file) {
  const zip = new AdmZip(file);
  const slides = zip.getEntries().filter((e) => /^ppt\/slides\/slide\d+\.xml$/.test(e.entryName));
  slides.sort((a, b) => Number(a.entryName.match(/(\d+)/)[1]) - Number(b.entryName.match(/(\d+)/)[1]));
  for (const e of zip.getEntries()) {
    if (e.isDirectory) continue;
    // only real XML parts; chart embeddings are binary xlsx
    if (!/\.(xml|rels)$/.test(e.entryName)) continue;
    const txt = zip.readAsText(e.entryName);
    const r = XMLValidator.validate(txt);
    check(r === true, `${e.entryName} malformed XML: ${JSON.stringify(r)}`);
  }
  return { zip, slides };
}

function verifySlideInvariants(xml, label, expectTransition, expectTiming) {
  const hasTrans = /<p:transition[\s>]/.test(xml) || /<mc:AlternateContent[\s>]/.test(xml);
  const hasTiming = /<p:timing>/.test(xml);
  if (expectTransition !== null) check(hasTrans === expectTransition, `${label}: transition present=${hasTrans}, expected=${expectTransition}`);
  if (expectTiming !== null) check(hasTiming === expectTiming, `${label}: timing present=${hasTiming}, expected=${expectTiming}`);

  // spid targets must exist
  const ids = new Set();
  for (const m of xml.matchAll(/<p:cNvPr id="(\d+)"/g)) ids.add(m[1]);
  for (const m of xml.matchAll(/<p:spTgt spid="(\d+)"/g)) {
    check(ids.has(m[1]), `${label}: spTgt spid=${m[1]} has no shape`);
  }
  // cTn ids unique
  const ctns = [...xml.matchAll(/<p:cTn id="(\d+)"/g)].map((m) => m[1]);
  check(new Set(ctns).size === ctns.length, `${label}: duplicate cTn ids`);
  // child order: transition (or its mc:AlternateContent wrapper) before timing
  const ti = Math.min(
    xml.indexOf("<p:transition"),
    xml.indexOf("<mc:AlternateContent") === -1 ? Infinity : xml.indexOf("<mc:AlternateContent")
  );
  const ti2 = xml.indexOf("<p:timing");
  if (ti !== -1 && ti2 !== -1) check(ti < ti2, `${label}: transition must precede timing`);
  return ids;
}

async function pythonReopen(file) {
  const code = `
from pptx import Presentation
p = Presentation(${JSON.stringify(file)})
n = len(p.slides)
assert n > 0, "no slides"
for i, s in enumerate(p.slides):
    _ = s.shapes
print("slides", n)
`;
  const out = execFileSync("python3", ["-c", code], { encoding: "utf8" });
  return out.trim();
}

// ===========================================================================
// A) all 24 modern transitions
// ===========================================================================
console.log("[A] modern transitions (24 types)");
const modernRes = await buildPptx(
  {
    out: "modern-transitions.pptx",
    title: "Modern Transitions",
    slides: MODERN.map((t) => ({
      kind: "bullets",
      title: "Transition " + t,
      bullets: ["one", "two"],
      transition: { type: t, duration: 650 },
    })),
  },
  WS
);
FILES.push("modern-transitions.pptx");
check(modernRes.file === "modern-transitions.pptx", "modern filename");
check(modernRes.slides === MODERN.length, `modern slide count ${modernRes.slides}`);
check(modernRes.transitions === MODERN.length, `modern transitions ${modernRes.transitions}`);
const mZip = verifyZip(path.join(WS, "modern-transitions.pptx"));
check(mZip.slides.length === MODERN.length, `modern zip slides ${mZip.slides.length}`);
mZip.slides.forEach((e, i) => {
  const type = MODERN[i];
  const ns = MODERN_NS[type];
  const xml = mZip.zip.readAsText(e.entryName);
  const label = `modern/${type}`;

  verifySlideInvariants(xml, label, true, true);

  // mc:AlternateContent (or plain p:transition) must be present
  check(/<mc:AlternateContent[\s>]|<p:transition[\s>]/.test(xml), `${label}: transition markup present`);

  // mc:Choice carries the right namespaced element
  const choice = (xml.match(/<mc:Choice[\s\S]*?<\/mc:Choice>/) || [])[0];
  check(!!choice, `${label}: mc:Choice present`);
  if (choice) {
    check(choice.includes(`Requires="${ns}"`), `${label}: Choice Requires="${ns}"`);
    check(choice.includes(`xmlns:${ns}="`), `${label}: Choice declares xmlns:${ns}`);
    check(choice.includes(`<${ns}:${type}`), `${label}: Choice element <${ns}:${type}> (choice: ${choice.slice(0, 220)})`);
  }

  // mc:Fallback degrades to a plain fade transition
  const fb = (xml.match(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/) || [])[0];
  check(!!fb, `${label}: mc:Fallback present`);
  check(!!fb && /<p:transition[^>]*>\s*<p:fade\/>\s*<\/p:transition>/.test(fb), `${label}: fallback is p:fade`);

  // whole slide validates
  const r = XMLValidator.validate(xml);
  check(r === true, `${label}: slide XML malformed: ${JSON.stringify(r)}`);
});

// ===========================================================================
// B) exit animations
// ===========================================================================
console.log("[B] exit animations");
const exitRes = await buildPptx(
  {
    out: "exit-animations.pptx",
    title: "Exit",
    slides: EXIT_PRESETS.map(([p]) => ({
      kind: "text",
      title: "Exit " + p,
      body: "Body copy exercising the " + p + " exit preset.",
      animation: { effectClass: "exit", preset: p, stagger: 200 },
    })),
  },
  WS
);
FILES.push("exit-animations.pptx");
check(exitRes.slides === EXIT_PRESETS.length, `exit slide count ${exitRes.slides}`);
const xZip = verifyZip(path.join(WS, "exit-animations.pptx"));
check(xZip.slides.length === EXIT_PRESETS.length, `exit zip slides ${xZip.slides.length}`);
xZip.slides.forEach((e, i) => {
  const [preset, pid] = EXIT_PRESETS[i];
  const label = `exit/${preset}`;
  const xml = xZip.zip.readAsText(e.entryName);
  verifySlideInvariants(xml, label, true, true);
  check(xml.includes('presetClass="exit"'), `${label}: presetClass="exit" present`);
  check(xml.includes(`presetID="${pid}" presetClass="exit"`), `${label}: presetID="${pid}" presetClass="exit"`);
  check(!xml.includes('presetClass="entr"'), `${label}: no stray entrance effects`);
  check(!xml.includes('presetClass="emph"'), `${label}: no stray emphasis effects`);
});

// ===========================================================================
// C) emphasis animations
// ===========================================================================
console.log("[C] emphasis animations");
const emphRes = await buildPptx(
  {
    out: "emph-animations.pptx",
    title: "Emph",
    slides: EMPH_PRESETS.map(([p]) => ({
      kind: "text",
      title: "Emph " + p,
      body: "Body copy exercising the " + p + " emphasis preset.",
      animation: { effectClass: "emph", preset: p, stagger: 200 },
    })),
  },
  WS
);
FILES.push("emph-animations.pptx");
check(emphRes.slides === EMPH_PRESETS.length, `emph slide count ${emphRes.slides}`);
const fZip = verifyZip(path.join(WS, "emph-animations.pptx"));
check(fZip.slides.length === EMPH_PRESETS.length, `emph zip slides ${fZip.slides.length}`);
fZip.slides.forEach((e, i) => {
  const [preset, pid, behavior] = EMPH_PRESETS[i];
  const label = `emph/${preset}`;
  const xml = fZip.zip.readAsText(e.entryName);
  verifySlideInvariants(xml, label, true, true);
  check(xml.includes('presetClass="emph"'), `${label}: presetClass="emph" present`);
  check(xml.includes(`presetID="${pid}" presetClass="emph"`), `${label}: presetID="${pid}" presetClass="emph"`);
  check(xml.includes(`<p:${behavior}`), `${label}: has <p:${behavior}>`);
  check(!xml.includes('presetClass="entr"'), `${label}: no stray entrance effects`);
  check(!xml.includes('presetClass="exit"'), `${label}: no stray exit effects`);
});

// ===========================================================================
// D) paragraph builds
// ===========================================================================
console.log("[D] paragraph builds");
const paraRes = await buildPptx(
  {
    out: "para-build.pptx",
    title: "Paragraph builds",
    animation: { trigger: "auto", stagger: 150 },
    slides: [
      // >6 bullets -> single multi-paragraph text shape (8 <a:p> runs)
      { kind: "bullets", title: "Eight points", bullets: Array.from({ length: 8 }, (_, i) => "point " + i) },
      // <=6 bullets -> one text shape per bullet, each single paragraph: no build
      { kind: "bullets", title: "Two points", bullets: ["only", "two"] },
    ],
  },
  WS
);
FILES.push("para-build.pptx");
check(paraRes.slides === 2, `para slide count ${paraRes.slides}`);
const dZip = verifyZip(path.join(WS, "para-build.pptx"));
check(dZip.slides.length === 2, `para zip slides ${dZip.slides.length}`);

{
  const xml = dZip.zip.readAsText(dZip.slides[0].entryName);
  const label = "para/multi";
  const ids = verifySlideInvariants(xml, label, true, true);

  // paragraph targets: <p:txEl><p:pRg st="N" end="N"/>
  // (each effect carries its target twice — once in p:set, once in the effect
  // behavior — so count distinct indices, not raw matches)
  const pRgs = [...xml.matchAll(/<p:pRg st="(\d+)" end="(\d+)"\/>/g)];
  const stSet = new Set(pRgs.map((m) => m[1]));
  check(stSet.size === 8, `${label}: 8 distinct paragraph indices, got ${stSet.size} (${[...stSet]})`);
  for (let i = 0; i < 8; i++) check(stSet.has(String(i)), `${label}: paragraph target st=${i} missing`);
  for (const m of pRgs) check(m[1] === m[2], `${label}: pRg st=${m[1]} end=${m[2]} must be equal`);

  // bldLst declares a paragraph build for the multi-paragraph shape
  const bldP = xml.match(/<p:bldP spid="(\d+)" grpId="0" build="p"(?:\s|\/)/);
  check(!!bldP, `${label}: bldP build="p" in bldLst`);
  if (bldP) {
    check(ids.has(bldP[1]), `${label}: bldP spid=${bldP[1]} exists`);
    const paraSpids = new Set(
      [...xml.matchAll(/<p:spTgt spid="(\d+)"><p:txEl><p:pRg/g)].map((m) => m[1])
    );
    check(paraSpids.size === 1 && paraSpids.has(bldP[1]),
      `${label}: all pRg targets share bldP spid ${bldP[1]} (got ${[...paraSpids]})`);
  }

  // multiple effect pars, each targeting a different paragraph index
  const effectPars = [...xml.matchAll(/<p:cTn id="\d+" presetID="\d+" presetClass="/g)];
  check(effectPars.length === 9, `${label}: 9 effect pars (header + 8 paragraphs), got ${effectPars.length}`);
}

{
  const xml = dZip.zip.readAsText(dZip.slides[1].entryName);
  const label = "para/single";
  verifySlideInvariants(xml, label, true, true);
  check(!/<p:pRg /.test(xml), `${label}: no paragraph targets for single-paragraph texts`);
  check(!/<p:bldP [^>]*build="p"/.test(xml), `${label}: no build="p" for single-paragraph texts`);
  check(/<p:bldP [^>]*build="whole"/.test(xml), `${label}: whole-shape build still declared`);
  const effs = [...xml.matchAll(/presetID="\d+" presetClass="/g)];
  check(effs.length === 5, `${label}: 5 effect pars (header + 2 numbers + 2 bullets), got ${effs.length}`);
}

// ===========================================================================
// E) chart builds
// ===========================================================================
console.log("[E] chart builds");
const chartRes = await buildPptx(
  {
    out: "chart-build.pptx",
    title: "Chart builds",
    slides: [
      // 3 labels -> auto chartBuild { mode: "category", steps: 3 }
      {
        kind: "chart", title: "By category", chart: "bar",
        series: [{ name: "Rev", labels: ["Q1", "Q2", "Q3"], values: [10, 25, 40] }],
      },
      // 1 label x 2 series -> auto chartBuild { mode: "series", steps: 2 }
      {
        kind: "chart", title: "By series", chart: "line",
        series: [
          { name: "A", labels: ["only"], values: [1, 2] },
          { name: "B", labels: ["only"], values: [3, 4] },
        ],
      },
    ],
  },
  WS
);
FILES.push("chart-build.pptx");
check(chartRes.slides === 2, `chartbuild slide count ${chartRes.slides}`);
const cZip = verifyZip(path.join(WS, "chart-build.pptx"));
check(cZip.slides.length === 2, `chartbuild zip slides ${cZip.slides.length}`);

{
  const xml = cZip.zip.readAsText(cZip.slides[0].entryName);
  const label = "chartbuild/category";
  const ids = verifySlideInvariants(xml, label, true, true);

  const cats = [...xml.matchAll(/<a:chart bldStep="category" categoryIdx="(\d+)"\/>/g)];
  const catSet = new Set(cats.map((m) => m[1]));
  check(catSet.size === 3, `${label}: 3 distinct categoryIdx targets, got ${catSet.size} (${[...catSet]})`);
  for (let i = 0; i < 3; i++) check(catSet.has(String(i)), `${label}: categoryIdx=${i} missing`);
  // one effect par per build step (+ the header): targets are duplicated
  // inside p:set/p:animEffect, so count effect pars to pin the step count
  const catEffs = [...xml.matchAll(/presetID="\d+" presetClass="/g)];
  check(catEffs.length === 4, `${label}: 4 effect pars (header + 3 category steps), got ${catEffs.length}`);

  const g = xml.match(/<p:bldGraphic spid="(\d+)" grpId="0"><p:bldSub><a:bldChart bld="category" animBg="1"\/>/);
  check(!!g, `${label}: bldGraphic bld="category" animBg="1" in bldLst`);
  if (g) {
    check(ids.has(g[1]), `${label}: bldGraphic spid=${g[1]} exists`);
    const chartSpids = new Set(
      [...xml.matchAll(/<p:spTgt spid="(\d+)"><p:graphicEl><a:chart/g)].map((m) => m[1])
    );
    check(chartSpids.size === 1 && chartSpids.has(g[1]),
      `${label}: all chart targets share bldGraphic spid ${g[1]} (got ${[...chartSpids]})`);
  }
}

{
  const xml = cZip.zip.readAsText(cZip.slides[1].entryName);
  const label = "chartbuild/series";
  const ids = verifySlideInvariants(xml, label, true, true);
  const series = [...xml.matchAll(/<a:chart bldStep="series" seriesIdx="(\d+)"\/>/g)];
  const serSet = new Set(series.map((m) => m[1]));
  check(serSet.size === 2, `${label}: 2 distinct seriesIdx targets, got ${serSet.size} (${[...serSet]})`);
  check(serSet.has("0") && serSet.has("1"), `${label}: seriesIdx 0 and 1 present`);
  const serEffs = [...xml.matchAll(/presetID="\d+" presetClass="/g)];
  check(serEffs.length === 3, `${label}: 3 effect pars (header + 2 series steps), got ${serEffs.length}`);
  const g = xml.match(/<p:bldGraphic spid="(\d+)" grpId="0"><p:bldSub><a:bldChart bld="series" animBg="1"\/>/);
  check(!!g, `${label}: bldGraphic bld="series" animBg="1" in bldLst`);
  if (g) check(ids.has(g[1]), `${label}: bldGraphic spid=${g[1]} exists`);
}

// ===========================================================================
// G) hostile inputs on the new fields (deck-level)
// ===========================================================================
console.log("[G] hostile inputs (v2 fields)");
let threw = false;
let hostile = null;
try {
  hostile = await buildPptx(
    {
      out: "hostile-v2.pptx",
      transition: { type: "morph", option: "DROP-THROUGH-WALL", duration: "abc" },
      animation: {
        effectClass: "bogus",
        preset: "not-real",
        stagger: -99999,
        duration: 999999,
        chartBuild: { mode: "weird", steps: -5 },
        paras: "abc",
      },
      slides: [
        { kind: "bullets", title: "h1", bullets: ["a", "b"], transition: { type: "cube", option: 123, duration: -40 }, animation: { effectClass: "exit", preset: "not-real-exit" } },
        { kind: "bullets", title: "h2", bullets: Array.from({ length: 8 }, (_, i) => "b" + i), animation: { paras: 0 } },
        { kind: "chart", title: "h3", chart: "bar", series: [{ name: "s", labels: ["a", "b"], values: [1, 2] }], animation: { chartBuild: { mode: "weird", steps: -5 } } },
        { kind: "text", title: "h4", body: "body", animation: { effectClass: "emph", preset: "bogus-emph", paras: "abc" } },
        { kind: "section", title: "h5", number: "07", subtitle: "sub", transition: { type: "not-a-transition", direction: "!!", duration: 1e9 } },
        { kind: "bullets", title: "h6", bullets: ["z"], transition: { type: "honeycomb", option: "weird", duration: "NaN" } },
        { kind: "kpi", title: "h7", cards: [{ value: { nested: true }, label: 42 }], animation: { effectClass: "exit", preset: 999, paras: -3 } },
        { kind: "chart", title: "h8", chart: "not-a-chart", series: [], animation: { chartBuild: { mode: null, steps: "abc" } } },
      ],
    },
    WS
  );
} catch (e) {
  threw = true;
  check(false, `hostile build threw: ${e.message}`);
}
check(!threw && !!hostile, "hostile deck built without throwing");
if (hostile) {
  FILES.push("hostile-v2.pptx");
  check(hostile.file === "hostile-v2.pptx", "hostile filename");
  check(hostile.slides === 8, `hostile slide count ${hostile.slides}`);
  check(hostile.transitions === 8, `hostile transitions ${hostile.transitions}`);
  const hZip = verifyZip(path.join(WS, "hostile-v2.pptx"));
  check(hZip.slides.length === 8, `hostile zip slides ${hZip.slides.length}`);
  hZip.slides.forEach((e, i) => {
    const xml = hZip.zip.readAsText(e.entryName);
    verifySlideInvariants(xml, `hostile/slide${i + 1}`, null, null);
    const r = XMLValidator.validate(xml);
    check(r === true, `hostile/slide${i + 1}: malformed XML ${JSON.stringify(r)}`);
  });
  // slide 0 overrides with hostile cube options; slides 1+ inherit the
  // hostile global morph — its bogus option must degrade to byObject
  const s0 = hZip.zip.readAsText(hZip.slides[0].entryName);
  check(s0.includes("<p14:cube/>"), "hostile cube transition emitted");
  const s1 = hZip.zip.readAsText(hZip.slides[1].entryName);
  check(s1.includes('<p159:morph option="byObject"/>'), "hostile morph option coerced to byObject");
}

// hostile values fed straight into the fragments (deck spec cannot reach
// entry-level paras/chartBuild, so exercise the enhancer's own defenses)
const NSDECL =
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" ' +
  'xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main" ' +
  'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const wrap = (frag) => `<r ${NSDECL}>${frag}</r>`;

const fragCases = [
  ["morph bad option", transitionXml({ type: "morph", option: "DROP-THROUGH" })],
  ["modern non-numeric duration", transitionXml({ type: "vortex", duration: "not-a-number" })],
  ["modern negative duration", transitionXml({ type: "box", duration: -5000 })],
  ["modern huge duration", transitionXml({ type: "rotate", duration: 1e12 })],
  ["classic bad direction", transitionXml({ type: "push", direction: "sideways", duration: 1e12 })],
  ["unknown transition type", transitionXml({ type: "definitely-not-real" })],
  ["transition none", transitionXml("none")],
  ["timing bogus effectClass", timingXml([{ id: 7, text: true }], { effectClass: "bogus", preset: "not-real" })],
  ["timing exit bogus preset", timingXml([{ id: 7, text: true, effectClass: "exit", preset: "nope" }], {})],
  ["timing emph bogus preset", timingXml([{ id: 7, text: true, effectClass: "emph", preset: "nope" }], {})],
  ["timing paras 0", timingXml([{ id: 7, text: true, paras: 0 }], {})],
  ["timing paras abc", timingXml([{ id: 7, text: true, paras: "abc" }], {})],
  ["timing paras negative", timingXml([{ id: 7, text: true, paras: -3 }], {})],
  ["timing chart weird steps -5", timingXml([{ id: 7, text: true, chartBuild: { mode: "weird", steps: -5 } }], {})],
  ["timing chart weird steps 3", timingXml([{ id: 7, text: true, chartBuild: { mode: "weird", steps: 3 } }], {})],
  ["timing chart fractional steps", timingXml([{ id: 7, text: true, chartBuild: { mode: "series", steps: 2.7 } }], {})],
  ["timing hostile config", timingXml([{ id: 7, text: true }], { effectClass: "bogus", preset: 999, stagger: "NaN", duration: -1 })],
  ["timing empty entries", timingXml([], { effectClass: "exit" })],
];
for (const [label, frag] of fragCases) {
  const r = XMLValidator.validate(wrap(frag));
  check(r === true, `hostile fragment [${label}] malformed: ${JSON.stringify(r)} :: ${String(frag).slice(0, 160)}`);
}
// hostile chartBuild with positive steps must still produce a valid category build
{
  const frag = timingXml([{ id: 7, text: true, chartBuild: { mode: "weird", steps: 3 } }], {});
  const idx = new Set([...frag.matchAll(/categoryIdx="(\d+)"/g)].map((m) => m[1]));
  check(idx.size === 3, `hostile chart mode falls back to category x3, got ${idx.size} distinct (${[...idx]})`);
  const effs = [...frag.matchAll(/presetID="\d+" presetClass="/g)];
  check(effs.length === 3, `hostile chart mode: 3 effect pars, got ${effs.length}`);
}
// hostile paras must not expand
{
  const frag = timingXml([{ id: 7, text: true, paras: "abc" }], {});
  check(!frag.includes("<p:pRg"), "hostile paras=abc does not expand to paragraph targets");
  const frag0 = timingXml([{ id: 7, text: true, paras: 0 }], {});
  check(!frag0.includes("<p:pRg"), "hostile paras=0 does not expand to paragraph targets");
}

// ===========================================================================
// H) regression: mega deck (all 13 kinds, classic transitions) + entrance presets
// ===========================================================================
console.log("[H] regression: mega deck + classic transitions");
const KINDS = [
  "title", "section", "agenda", "bullets", "twoColumn", "table", "text",
  "process", "kpi", "quote", "timeline", "compare", "chart",
];
const CLASSIC = [
  "fade", "push", "wipe", "split", "cover", "pull", "cut", "dissolve",
  "zoom", "blinds", "comb", "checker", "circle",
];
const KIND_CONTENT = {
  title: { title: "Mega Deck", subtitle: "v2 regression" },
  section: { title: "Section", number: "01", subtitle: "block" },
  agenda: { title: "Agenda", bullets: ["A", "B", "C"] },
  bullets: { title: "Points", bullets: ["a", "b", "c"] },
  twoColumn: { title: "Cols", left: { heading: "L", bullets: ["l1", "l2"] }, right: { heading: "R", bullets: ["r1"] } },
  table: { title: "Tbl", headers: ["A", "B"], rows: [["1", "2"], ["3", "4"]] },
  text: { title: "Text", body: "Body text goes here." },
  process: { title: "Flow", steps: ["s1", "s2", "s3"] },
  kpi: { title: "KPI", cards: [{ value: "10", label: "x", delta: "+1" }, { value: "4", label: "y" }] },
  quote: { title: "Q", quote: "Simple quote.", attribution: "Someone" },
  timeline: { title: "TL", items: [{ date: "Q1", label: "One" }, { date: "Q2", label: "Two" }] },
  compare: { title: "VS", left: { heading: "Us", bullets: ["fast"] }, right: { heading: "Them", bullets: ["slow"] } },
  chart: { title: "Ch", chart: "bar", series: [{ name: "S", labels: ["a", "b"], values: [1, 2] }] },
};
const mega = await buildPptx(
  {
    out: "mega-v2.pptx",
    title: "Mega",
    subtitle: "regression",
    transition: "fade",
    slides: KINDS.map((k, i) => ({ kind: k, ...KIND_CONTENT[k], transition: CLASSIC[i] })),
  },
  WS
);
FILES.push("mega-v2.pptx");
check(mega.slides === 13, `mega slide count ${mega.slides}`);
check(mega.transitions === 13, `mega transitions ${mega.transitions}`);
check(mega.animations > 20, `mega animations ${mega.animations}`);
const megaZip = verifyZip(path.join(WS, "mega-v2.pptx"));
check(megaZip.slides.length === 13, `mega zip slides ${megaZip.slides.length}`);
megaZip.slides.forEach((e, i) => {
  const xml = megaZip.zip.readAsText(e.entryName);
  const label = `mega/${KINDS[i]}`;
  verifySlideInvariants(xml, label, true, true);
  // the transition must emit the element the type asks for, not a fallback
  check(new RegExp(`<p:${CLASSIC[i]}[\\s/>]`).test(xml),
    `${label}: classic transition "${CLASSIC[i]}" must emit <p:${CLASSIC[i]}/> (transitionXml fell back to <p:fade/>)`);
  check(xml.includes('presetClass="entr"'), `${label}: entrance effects present`);
  const r = XMLValidator.validate(xml);
  check(r === true, `${label}: malformed XML ${JSON.stringify(r)}`);
});

console.log("[H2] regression: all entrance presets");
const presetRes = await buildPptx(
  {
    out: "presets-v2.pptx",
    title: "Presets",
    animation: { trigger: "auto" },
    slides: ALL_PRESETS.map((p) => ({
      kind: "bullets",
      title: "Preset " + p,
      bullets: ["one", "two", "three"],
      animation: { preset: p, direction: p === "wheel" ? 4 : undefined, stagger: 300 },
    })),
  },
  WS
);
FILES.push("presets-v2.pptx");
check(presetRes.slides === ALL_PRESETS.length, `preset slide count ${presetRes.slides}`);
check(presetRes.animations >= ALL_PRESETS.length * 3, `preset animations ${presetRes.animations}`);
const pZip = verifyZip(path.join(WS, "presets-v2.pptx"));
check(pZip.slides.length === ALL_PRESETS.length, `preset zip slides ${pZip.slides.length}`);
pZip.slides.forEach((e, i) => {
  const preset = ALL_PRESETS[i];
  const label = `preset/${preset}`;
  const xml = pZip.zip.readAsText(e.entryName);
  verifySlideInvariants(xml, label, true, true);
  check(xml.includes('presetClass="entr"'), `${label}: presetClass="entr"`);
  check(xml.includes(`presetID="${PRESET_IDS[preset]}" presetClass="entr"`),
    `${label}: presetID="${PRESET_IDS[preset]}" presetClass="entr"`);
  const r = XMLValidator.validate(xml);
  check(r === true, `${label}: malformed XML ${JSON.stringify(r)}`);
});

// ===========================================================================
// F) python-pptx reopen (real OOXML parser) on every deck
// ===========================================================================
console.log("[F] python-pptx reopen");
for (const f of FILES) {
  try {
    const out = await pythonReopen(path.join(WS, f));
    check(out.startsWith("slides"), `python reopen ${f}: ${out}`);
    console.log(`  ${f}: ${out}`);
  } catch (e) {
    check(false, `python reopen ${f} threw: ${e.stderr || e.message}`);
  }
}

// ===========================================================================
// result
// ===========================================================================
if (failures) {
  console.error(`\n${failures} FAILURE(S)`);
  process.exit(1);
}
console.log("\nALL PPTX V2 TESTS PASSED");
