// Full coverage test for the pptx builder: all slide kinds, all transitions,
// all animation presets, both themes, hostile inputs.
// Verifies: zip XML well-formedness, transition/timing presence, spid targets,
// unique cTn ids, and reopening with python-pptx (real OOXML parser).
import { buildPptx } from "../server/tools/pptx.js";
import AdmZip from "adm-zip";
import { XMLValidator } from "fast-xml-parser";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";

const WS = "/tmp/officeai-pptx-test";
fs.rmSync(WS, { recursive: true, force: true });
fs.mkdirSync(WS, { recursive: true });

let failures = 0;
const check = (cond, msg) => {
  if (!cond) {
    failures += 1;
    console.error("  FAIL: " + msg);
  }
};

const ALL_TRANSITIONS = [
  "none", "fade", "push", "wipe", "split", "cover", "pull", "cut", "dissolve", "zoom",
  "blinds", "comb", "checker", "circle", "diamond", "plus", "strips", "wedge", "wheel",
  "random", "randomBar",
];
const ALL_PRESETS = [
  "fade", "fly", "wipe", "zoom", "split", "blinds", "checker", "circle", "diamond",
  "plus", "box", "wheel", "strips", "dissolve", "randombar", "wedge", "appear",
];

function verifyZip(file) {
  const zip = new AdmZip(file);
  const slides = zip.getEntries().filter((e) => /^ppt\/slides\/slide\d+\.xml$/.test(e.entryName));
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
  const hasTrans = /<p:transition[\s>]/.test(xml);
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
  // child order: transition before timing
  const ti = xml.indexOf("<p:transition"), ti2 = xml.indexOf("<p:timing");
  if (ti !== -1 && ti2 !== -1) check(ti < ti2, `${label}: transition must precede timing`);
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

// ---- Test 1: mega deck, every slide kind, dark ----
console.log("[1] mega deck: all kinds (dark)");
const mega = await buildPptx(
  {
    out: "mega.pptx",
    title: "Mega Deck",
    subtitle: "all kinds",
    theme: "dark",
    transition: "fade",
    slides: [
      { kind: "title", title: "Mega Deck", subtitle: "full coverage" },
      { kind: "section", title: "Agenda block", number: "01" },
      { kind: "agenda", title: "Agenda", bullets: ["One", "Two", "Three", "Four"] },
      { kind: "bullets", title: "Points", bullets: ["a", "b", "c", "d", "e", "f"] },
      { kind: "bullets", title: "Wall", bullets: Array.from({ length: 9 }, (_, i) => "item " + i) },
      { kind: "twoColumn", title: "Compare cols", left: { heading: "Left", bullets: ["l1", "l2"] }, right: { heading: "Right", bullets: ["r1", "r2"] } },
      { kind: "table", title: "Table", headers: ["A", "B", "C"], rows: [["1", "2", "3"], ["4", "5", "6"]] },
      { kind: "text", title: "Body", body: "Long form paragraph text goes here." },
      { kind: "process", title: "Flow", steps: ["Discover", "Design", "Build", "Ship"] },
      { kind: "kpi", title: "KPIs", cards: [{ value: "12.4M", label: "Revenue", delta: "+18%" }, { value: "98%", label: "Uptime", delta: "+2%" }, { value: "4.9", label: "Rating", delta: "+0.3" }] },
      { kind: "quote", title: "Quote", quote: "Simplicity is the ultimate sophistication.", attribution: "Leonardo da Vinci" },
      { kind: "timeline", title: "Roadmap", items: [{ date: "Q1", label: "Launch beta" }, { date: "Q2", label: "GA release" }, { date: "Q3", label: "Enterprise" }, { date: "Q4", label: "Global" }] },
      { kind: "compare", title: "Us vs Them", left: { heading: "Us", bullets: ["fast", "cheap"] }, right: { heading: "Them", bullets: ["slow", "pricey"] } },
      { kind: "chart", title: "Growth", chart: "bar", series: [{ name: "Rev", labels: ["Q1", "Q2", "Q3"], values: [10, 25, 40] }] },
      { kind: "chart", title: "Share", chart: "pie", series: [{ name: "Share", labels: ["A", "B", "C"], values: [50, 30, 20] }] },
      { kind: "chart", title: "Trend", chart: "line", series: [{ name: "Users", labels: ["Jan", "Feb", "Mar"], values: [5, 9, 16] }] },
      { kind: "chart", title: "Area", chart: "area", series: [{ name: "Load", labels: ["a", "b", "c"], values: [1, 4, 2] }] },
      { kind: "chart", title: "Ring", chart: "doughnut", series: [{ name: "Mix", labels: ["x", "y"], values: [60, 40] }] },
      { kind: "bogus-kind-fallback", title: "Fallback" },
    ],
  },
  WS
);
check(mega.file === "mega.pptx", "mega filename");
check(mega.slides === 19, `mega slide count ${mega.slides}`);
check(mega.animations > 30, `mega animations ${mega.animations}`);
check(mega.transitions === 19, `mega transitions ${mega.transitions}`);
const megaZip = verifyZip(path.join(WS, "mega.pptx"));
check(megaZip.slides.length === 19, `mega zip slides ${megaZip.slides.length}`);
megaZip.slides.forEach((e, i) => {
  verifySlideInvariants(megaZip.zip.readAsText(e.entryName), `mega/slide${i + 1}`, true, true);
});

// ---- Test 2: every transition type ----
console.log("[2] all transitions");
const transSlides = ALL_TRANSITIONS.map((t, i) => ({
  kind: "bullets",
  title: "Transition " + t,
  bullets: ["one", "two"],
  transition: t,
}));
const transRes = await buildPptx({ out: "transitions.pptx", title: "T", slides: transSlides }, WS);
check(transRes.slides === ALL_TRANSITIONS.length, "transition slide count");
const tZip = verifyZip(path.join(WS, "transitions.pptx"));
tZip.slides.forEach((e, i) => {
  const xml = tZip.zip.readAsText(e.entryName);
  const want = ALL_TRANSITIONS[i] !== "none";
  verifySlideInvariants(xml, `trans/${ALL_TRANSITIONS[i]}`, want, true);
});

// ---- Test 3: every animation preset ----
console.log("[3] all animation presets");
const presetSlides = ALL_PRESETS.map((p) => ({
  kind: "bullets",
  title: "Preset " + p,
  bullets: ["one", "two", "three"],
  animation: { preset: p, direction: p === "wheel" ? 4 : undefined, stagger: 300 },
}));
const presetRes = await buildPptx({ out: "presets.pptx", title: "P", animation: { trigger: "auto" }, slides: presetSlides }, WS);
check(presetRes.slides === ALL_PRESETS.length, "preset slide count");
check(presetRes.animations >= ALL_PRESETS.length * 3, `preset animations ${presetRes.animations}`);
const pZip = verifyZip(path.join(WS, "presets.pptx"));
pZip.slides.forEach((e, i) => {
  verifySlideInvariants(pZip.zip.readAsText(e.entryName), `preset/${ALL_PRESETS[i]}`, true, true);
});

// ---- Test 4: light theme + triggers ----
console.log("[4] light theme + trigger modes");
const light = await buildPptx(
  {
    out: "light.pptx",
    title: "Light",
    theme: "light",
    transition: { type: "push", direction: "u", duration: 500 },
    slides: [
      { kind: "title", title: "Light Deck" },
      { kind: "bullets", title: "Auto", bullets: ["a", "b"], animation: { trigger: "auto", stagger: 200 } },
      { kind: "process", title: "Cascade", steps: ["s1", "s2", "s3"], animation: { trigger: "cascade" } },
      { kind: "kpi", title: "Click", cards: [{ value: "1", label: "x" }], animation: { trigger: "click" } },
      { kind: "section", title: "End", number: "09", transition: "none" },
    ],
  },
  WS
);
check(light.transitions === 4, `light transitions (none excluded) got ${light.transitions}`);
const lZip = verifyZip(path.join(WS, "light.pptx"));
const lightExpect = [true, true, true, true, false];
lZip.slides.forEach((e, i) => {
  verifySlideInvariants(lZip.zip.readAsText(e.entryName), `light/slide${i + 1}`, lightExpect[i], true);
});

// ---- Test 5: hostile inputs never corrupt ----
console.log("[5] hostile inputs");
let threw = false;
try {
  await buildPptx({ out: "empty.pptx", slides: [] }, WS);
} catch { threw = true; }
check(threw, "empty slides must throw");

const weird = await buildPptx(
  {
    out: "weird.pptx",
    transition: { type: "not-a-real-transition", direction: "!!" },
    animation: { preset: "not-a-preset", stagger: -99999, duration: 999999 },
    slides: [
      { kind: "table", title: "x".repeat(500), headers: [], rows: [] },
      { kind: "process", title: "p", steps: [] },
      { kind: "chart", title: "c", chart: "not-a-chart", series: [] },
      { kind: "kpi", title: "k", cards: [{ value: { nested: true } }] },
      { kind: "timeline", title: "t", items: [null, 42, "ok"] },
      { kind: "quote", title: "<script>alert(1)</script>", quote: "a<b>&c\"d", attribution: 12345 },
    ],
  },
  WS
);
check(weird.file === "weird.pptx", "weird built");
const wZip = verifyZip(path.join(WS, "weird.pptx"));
check(wZip.slides.length === 6, "weird slides");
wZip.slides.forEach((e, i) => verifySlideInvariants(wZip.zip.readAsText(e.entryName), `weird/slide${i + 1}`, null, null));

// XML escaping check: raw < must not leak into slide xml as text
const wXml = wZip.zip.readAsText("ppt/slides/slide6.xml");
check(!wXml.includes("<script>"), "script tag must be escaped, not raw");

// ---- Test 6: python-pptx reopen (real parser) ----
console.log("[6] python-pptx reopen");
for (const f of ["mega.pptx", "transitions.pptx", "presets.pptx", "light.pptx", "weird.pptx"]) {
  try {
    const out = await pythonReopen(path.join(WS, f));
    check(out.startsWith("slides"), `python reopen ${f}: ${out}`);
    console.log(`  ${f}: ${out}`);
  } catch (e) {
    check(false, `python reopen ${f} threw: ${e.stderr || e.message}`);
  }
}

// ---- result ----
if (failures) {
  console.error(`\n${failures} FAILURE(S)`);
  process.exit(1);
}
console.log("\nALL PPTX TESTS PASSED");
