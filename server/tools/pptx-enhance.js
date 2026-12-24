// Injects OOXML <p:transition> and <p:timing> (animations) into pptxgenjs output.
// pptxgenjs cannot emit these; PowerPoint reads them from the slide XML directly.
// Every fragment is XML-validated before injection; anything invalid is dropped
// so the archive can never be corrupted.
import AdmZip from "adm-zip";
import { XMLValidator } from "fast-xml-parser";

const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"';
const P15 = 'xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"';
const P159 = 'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"';
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

function validXml(s) {
  try {
    return XMLValidator.validate(s) === true;
  } catch {
    return false;
  }
}

// ---------- transitions ----------

const TRANSITION_DIRS = {
  push: ["u", "d", "l", "r"],
  wipe: ["u", "d", "l", "r"],
  cover: ["u", "d", "l", "r", "lu", "ru", "ld", "rd"],
  pull: ["u", "d", "l", "r", "lu", "ru", "ld", "rd"],
  split: ["horz-in", "horz-out", "vert-in", "vert-out"],
  blinds: ["horz", "vert"],
  comb: ["horz", "vert"],
  checker: ["horz", "vert"],
  randomBar: ["horz", "vert"],
  zoom: ["in", "out"],
  cut: ["all", "in", "out"],
  fade: [],
  dissolve: [],
  circle: [],
  diamond: [],
  wedge: [],
  wheel: [],
  random: [],
  plus: [],
  strips: ["lu", "ru", "ld", "rd"],
  none: [],
};

// modern transitions PowerPoint2010+ ships; emitted as mc:AlternateContent so
// older readers fall back to fade instead of choking on unknown elements.
const MODERN_NS = {
  // 2010 (p14)
  flip: "p14", gallery: "p14", honeycomb: "p14", glitter: "p14", vortex: "p14",
  switch: "p14", shred: "p14", window: "p14", doors: "p14", cube: "p14",
  box: "p14", airplane: "p14", origami: "p14", fracture: "p14", ripple: "p14",
  // 2013 (p15)
  pan: "p15", ferrisWheel: "p15", conveyor: "p15", rotate: "p15", clock: "p15",
  orb: "p15", doorway: "p15", shapes: "p15",
  // 2015+ (p159)
  morph: "p159",
};

function modernTransitionXml(type, dur, t) {
  const prefix = MODERN_NS[type];
  const nsAttr = prefix === "p14" ? P14 : prefix === "p15" ? P15 : P159;
  let inner;
  if (type === "morph") {
    const opt = ["byObject", "byWord", "byChar"].includes(t.option) ? t.option : "byObject";
    inner = `<${prefix}:morph option="${opt}"/>`;
  } else {
    inner = `<${prefix}:${type}/>`;
  }
  const spd = dur < 400 ? "fast" : dur > 900 ? "slow" : "med";
  const choice =
    `<mc:Choice xmlns:${prefix}="${prefix === "p14" ? "http://schemas.microsoft.com/office/powerpoint/2010/main" : prefix === "p15" ? "http://schemas.microsoft.com/office/powerpoint/2012/main" : "http://schemas.microsoft.com/office/powerpoint/2015/09/main"}" Requires="${prefix}">` +
    `<p:transition spd="${spd}" ${P14} p14:dur="${dur}">${inner}</p:transition>` +
    `</mc:Choice>`;
  const fallback =
    `<mc:Fallback><p:transition spd="${spd}"><p:fade/></p:transition></mc:Fallback>`;
  return `<mc:AlternateContent ${MC}>${choice}${fallback}</mc:AlternateContent>`;
}

export function transitionXml(spec) {
  const t = typeof spec === "string" ? { type: spec } : spec || {};
  const type = String(t.type || "fade");
  if (type === "none") return "";
  const dur = Math.min(3000, Math.max(100, Number(t.duration) || 700));

  if (MODERN_NS[type]) return modernTransitionXml(type, dur, t);

  const allowed = TRANSITION_DIRS[type];
  if (!allowed) return `<p:transition spd="med" ${P14} p14:dur="${dur}"><p:fade/></p:transition>`;

  const dir = t.direction ? String(t.direction) : null;
  let inner;
  switch (type) {
    case "fade":
      inner = `<p:fade${t.throughBlack ? ' thruBlk="1"' : ""}/>`; break;
    case "push":
    case "wipe":
      inner = `<p:${type} dir="${allowed.includes(dir) ? dir : "u"}"/>`; break;
    case "cover":
    case "pull":
      inner = `<p:${type} dir="${allowed.includes(dir) ? dir : "d"}"/>`; break;
    case "split": {
      const d = allowed.includes(dir) ? dir : "vert-out";
      const [orient, io] = d.split("-");
      inner = `<p:split orient="${orient}" dir="${io}"/>`; break;
    }
    case "blinds":
    case "comb":
    case "checker":
    case "randomBar":
      inner = `<p:${type} dir="${allowed.includes(dir) ? dir : "horz"}"/>`; break;
    case "zoom":
      inner = `<p:zoom dir="${allowed.includes(dir) ? dir : "in"}"/>`; break;
    case "cut":
      inner = `<p:cut${dir && allowed.includes(dir) && dir !== "all" ? ` rng="${dir}"` : ""}/>`; break;
    case "wheel": {
      const spokes = [1, 2, 3, 4, 8].includes(Number(t.spokes)) ? Number(t.spokes) : 1;
      inner = `<p:wheel spokes="${spokes}"/>`; break;
    }
    case "strips":
      inner = `<p:strips dir="${allowed.includes(dir) ? dir : "lu"}"/>`; break;
    case "dissolve":
    case "circle":
    case "diamond":
    case "wedge":
    case "random":
    case "plus":
      inner = `<p:${type}/>`; break;
    default:
      inner = `<p:fade/>`;
  }
  const spd = dur < 400 ? "fast" : dur > 900 ? "slow" : "med";
  return `<p:transition spd="${spd}" ${P14} p14:dur="${dur}">${inner}</p:transition>`;
}

// ---------- animation targets ----------

const spTgt = (spid) => `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;
const spTgtPara = (spid, i) =>
  `<p:tgtEl><p:spTgt spid="${spid}"><p:txEl><p:pRg st="${i}" end="${i}"/></p:txEl></p:spTgt></p:tgtEl>`;
const spTgtChart = (spid, step, idx) => {
  const attr = step === "series" ? `seriesIdx="${idx}"` : `categoryIdx="${idx}"`;
  return `<p:tgtEl><p:spTgt spid="${spid}"><p:graphicEl><a:chart bldStep="${step}" ${attr}/></p:graphicEl></p:spTgt></p:tgtEl>`;
};

// ---------- behaviors ----------

class Ids {
  constructor() { this.n = 1; }
  next() { this.n += 1; return this.n; }
}

function setVisibility(ids, tgt, val) {
  return `<p:set><p:cBhvr><p:cTn id="${ids.next()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>` +
    `${tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>` +
    `<p:to><p:strVal val="${val || "visible"}"/></p:to></p:set>`;
}

function animEffect(ids, tgt, transition, filter, dur) {
  return `<p:animEffect transition="${transition}" filter="${filter}"><p:cBhvr><p:cTn id="${ids.next()}" dur="${dur}"/>` +
    `${tgt}</p:cBhvr></p:animEffect>`;
}

function animScale(ids, tgt, from, to, dur, delay) {
  return `<p:animScale><p:cBhvr><p:cTn id="${ids.next()}" dur="${dur}" fill="hold">` +
    (delay ? `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>` : "") +
    `</p:cTn>${tgt}</p:cBhvr>` +
    `<p:from x="${from}" y="${from}"/><p:to x="${to}" y="${to}"/></p:animScale>`;
}

function animRot(ids, tgt, from, to, dur, delay) {
  return `<p:animRot by="${to - from}"><p:cBhvr><p:cTn id="${ids.next()}" dur="${dur}" fill="hold">` +
    (delay ? `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>` : "") +
    `</p:cTn>${tgt}</p:cBhvr></p:animRot>`;
}

function animMotion(ids, tgt, attr, fromVal, toVal, dur) {
  return `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base">` +
    `<p:cTn id="${ids.next()}" dur="${dur}" fill="hold"/>` +
    `${tgt}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr>` +
    `<p:tavLst><p:tav tm="0"><p:val><p:strVal val="${fromVal}"/></p:val></p:tav>` +
    `<p:tav tm="100000"><p:val><p:strVal val="${toVal}"/></p:val></p:tav></p:tavLst></p:anim>`;
}

// ---------- effect bodies ----------

// direction bits: top=1 right=2 bottom=4 left=8 in=16 out=32
const DIR = {
  top:    { sub: 1,  wipe: "wipe(up)" },
  right:  { sub: 2,  wipe: "wipe(right)" },
  bottom: { sub: 4,  wipe: "wipe(down)" },
  left:   { sub: 8,  wipe: "wipe(left)" },
  in:     { sub: 16 },
  out:    { sub: 32 },
};
const dirKey = (d) => {
  const m = { up: "top", down: "bottom", fromtop: "top", frombottom: "bottom", fromleft: "left", fromright: "right" };
  const k = String(d || "bottom").toLowerCase();
  return m[k] || (DIR[k] ? k : "bottom");
};

const FLY_FROM = {
  left:  { attr: "ppt_x", from: "-#ppt_w/2" },
  right: { attr: "ppt_x", from: "1+#ppt_w/2" },
  top:   { attr: "ppt_y", from: "-#ppt_h/2" },
  bottom:{ attr: "ppt_y", from: "1+#ppt_h/2" },
};

/** Build child list for one effect. Returns {presetID, presetClass, sub, inner} */
function effectBody(ids, tgt, preset, direction, dur, effectClass) {
  const p = String(preset || "fade").toLowerCase();
  const d = dirKey(direction);
  const cls = effectClass === "exit" ? "exit" : effectClass === "emph" ? "emph" : "entr";

  // ---- exit ----
  if (cls === "exit") {
    switch (p) {
      case "disappear":
      case "appear":
        return { presetID: 1, presetClass: "exit", sub: 0, inner: setVisibility(ids, tgt, "hidden") };
      case "fadeout":
      case "fade":
        return { presetID: 10, presetClass: "exit", sub: 0, inner: animEffect(ids, tgt, "out", "fade", dur) };
      case "flyout":
      case "fly": {
        const m = FLY_FROM[d] || FLY_FROM.bottom;
        const toVal = m.attr === "ppt_x" ? (d === "left" ? "-#ppt_w/2" : "1+#ppt_w/2") : (d === "top" ? "-#ppt_h/2" : "1+#ppt_h/2");
        return { presetID: 2, presetClass: "exit", sub: DIR[d].sub, inner: animMotion(ids, tgt, m.attr, "#" + m.attr, toVal, dur) };
      }
      case "wipeout":
      case "wipe":
        return { presetID: 22, presetClass: "exit", sub: DIR[d].sub, inner: animEffect(ids, tgt, "out", DIR[d].wipe, dur) };
      case "zoomout":
      case "zoom":
        return { presetID: 23, presetClass: "exit", sub: d === "in" ? 16 : 32,
          inner: animEffect(ids, tgt, "out", "fade", dur) + animScale(ids, tgt, 100000, 0, dur) };
      case "boxout":
      case "box":
        return { presetID: 4, presetClass: "exit", sub: 32, inner: animEffect(ids, tgt, "out", "box(out)", dur) };
      case "circleout":
      case "circle":
        return { presetID: 6, presetClass: "exit", sub: 32, inner: animEffect(ids, tgt, "out", "circle(out)", dur) };
      case "dissolve":
        return { presetID: 9, presetClass: "exit", sub: 0, inner: animEffect(ids, tgt, "out", "dissolve", dur) };
      default:
        return { presetID: 10, presetClass: "exit", sub: 0, inner: animEffect(ids, tgt, "out", "fade", dur) };
    }
  }

  // ---- emphasis ----
  if (cls === "emph") {
    switch (p) {
      case "pulse":
        return { presetID: 6, presetClass: "emph", sub: 0,
          inner: animScale(ids, tgt, 100000, 115000, Math.floor(dur / 2)) +
                 animScale(ids, tgt, 115000, 100000, Math.floor(dur / 2), Math.floor(dur / 2)) };
      case "growshrink":
      case "grow":
        return { presetID: 13, presetClass: "emph", sub: 0,
          inner: animScale(ids, tgt, 100000, 150000, Math.floor(dur / 2)) +
                 animScale(ids, tgt, 150000, 100000, Math.floor(dur / 2), Math.floor(dur / 2)) };
      case "spin":
        return { presetID: 8, presetClass: "emph", sub: 0, inner: animRot(ids, tgt, 0, 21600000, dur) };
      case "teeter":
        return { presetID: 23, presetClass: "emph", sub: 0,
          inner: animRot(ids, tgt, -450000, 450000, Math.floor(dur / 2)) +
                 animRot(ids, tgt, 450000, -450000, Math.floor(dur / 2), Math.floor(dur / 2)) };
      case "transparency":
        return { presetID: 51, presetClass: "emph", sub: 0, inner: animEffect(ids, tgt, "in", "fade", dur) };
      default:
        return { presetID: 6, presetClass: "emph", sub: 0,
          inner: animScale(ids, tgt, 100000, 115000, dur) };
    }
  }

  // ---- entrance (classic) ----
  const vis = setVisibility(ids, tgt, "visible");
  switch (p) {
    case "appear":
      return { presetID: 1, presetClass: "entr", sub: 0, inner: vis };
    case "fade":
      return { presetID: 10, presetClass: "entr", sub: 0, inner: vis + animEffect(ids, tgt, "in", "fade", dur) };
    case "fly": {
      const m = FLY_FROM[d] || FLY_FROM.bottom;
      return { presetID: 2, presetClass: "entr", sub: DIR[d].sub,
        inner: vis + animMotion(ids, tgt, m.attr, m.from, "#" + m.attr, dur) };
    }
    case "wipe":
      return { presetID: 22, presetClass: "entr", sub: DIR[d].sub, inner: vis + animEffect(ids, tgt, "in", DIR[d].wipe, dur) };
    case "zoom": {
      const out = d === "out";
      const scale = out ? animScale(ids, tgt, 150000, 100000, dur) : animScale(ids, tgt, 0, 100000, dur);
      return { presetID: 23, presetClass: "entr", sub: out ? 32 : 16,
        inner: vis + animEffect(ids, tgt, "in", "fade", dur) + scale };
    }
    case "split": {
      const dir = String(direction || "vert-in");
      const [orient, io] = dir.includes("-") ? dir.split("-") : ["vert", dir];
      const sub = (io === "in" ? 16 : 32) | (orient === "vert" ? 5 : 10);
      const filter = `barn(${io}${orient === "vert" ? "Vertical" : "Horizontal"})`;
      return { presetID: 16, presetClass: "entr", sub, inner: vis + animEffect(ids, tgt, "in", filter, dur) };
    }
    case "blinds": {
      const horz = String(direction || "horz") !== "vert";
      return { presetID: 3, presetClass: "entr", sub: horz ? 10 : 5,
        inner: vis + animEffect(ids, tgt, "in", `blinds(${horz ? "horizontal" : "vertical"})`, dur) };
    }
    case "checker": {
      const horz = String(direction || "horz") !== "vert";
      return { presetID: 5, presetClass: "entr", sub: horz ? 10 : 5,
        inner: vis + animEffect(ids, tgt, "in", `checkerboard(${horz ? "across" : "down"})`, dur) };
    }
    case "circle":
      return { presetID: 6, presetClass: "entr", sub: d === "out" ? 32 : 16, inner: vis + animEffect(ids, tgt, "in", `circle(${d === "out" ? "out" : "in"})`, dur) };
    case "diamond":
      return { presetID: 8, presetClass: "entr", sub: d === "out" ? 32 : 16, inner: vis + animEffect(ids, tgt, "in", `diamond(${d === "out" ? "out" : "in"})`, dur) };
    case "plus":
      return { presetID: 13, presetClass: "entr", sub: d === "out" ? 32 : 16, inner: vis + animEffect(ids, tgt, "in", `plus(${d === "out" ? "out" : "in"})`, dur) };
    case "box":
      return { presetID: 4, presetClass: "entr", sub: d === "out" ? 32 : 16, inner: vis + animEffect(ids, tgt, "in", `box(${d === "out" ? "out" : "in"})`, dur) };
    case "wheel": {
      const spokes = [1, 2, 3, 4, 8].includes(Number(direction)) ? Number(direction) : 1;
      return { presetID: 21, presetClass: "entr", sub: spokes, inner: vis + animEffect(ids, tgt, "in", `wheel(${spokes})`, dur) };
    }
    case "strips": {
      const map = { ld: [12, "strips(downLeft)"], ru: [3, "strips(upRight)"], lu: [9, "strips(upLeft)"], rd: [6, "strips(downRight)"] };
      const [sub, filter] = map[String(direction || "ld")] || map.ld;
      return { presetID: 18, presetClass: "entr", sub, inner: vis + animEffect(ids, tgt, "in", filter, dur) };
    }
    case "dissolve":
      return { presetID: 9, presetClass: "entr", sub: 0, inner: vis + animEffect(ids, tgt, "in", "dissolve", dur) };
    case "randombar": {
      const horz = String(direction || "horz") !== "vert";
      return { presetID: 14, presetClass: "entr", sub: horz ? 10 : 5,
        inner: vis + animEffect(ids, tgt, "in", `randombar(${horz ? "horizontal" : "vertical"})`, dur) };
    }
    case "wedge":
      return { presetID: 20, presetClass: "entr", sub: 0, inner: vis + animEffect(ids, tgt, "in", "wedge", dur) };
    default:
      return { presetID: 10, presetClass: "entr", sub: 0, inner: vis + animEffect(ids, tgt, "in", "fade", dur) };
  }
}

// ---------- timing ----------

/**
 * animEntries: [{ id, text?, paras?, preset?, direction?, effectClass?, wave?,
 *                 chartBuild?: { mode: "category"|"series", steps: n } }]
 * anim: { preset, direction, effectClass, trigger: "auto"|"cascade"|"click", stagger, duration }
 */
export function timingXml(animEntries, anim) {
  if (!animEntries || !animEntries.length) return "";
  const conf = {
    preset: (anim && anim.preset) || "fade",
    direction: anim && anim.direction,
    effectClass: (anim && anim.effectClass) || "entr",
    trigger: (anim && anim.trigger) || "auto",
    stagger: Math.max(0, Math.min(3000, Number(anim && anim.stagger) || 450)),
    duration: Math.max(100, Math.min(3000, Number(anim && anim.duration) || 600)),
  };

  const ids = new Ids();
  ids.n = 1; // next() -> 2 for mainSeq

  // expand entries into concrete effects (paragraph builds, chart builds)
  const expanded = [];
  for (const e of animEntries) {
    const preset = e.preset || conf.preset;
    const direction = e.direction !== undefined ? e.direction : conf.direction;
    const effectClass = e.effectClass || conf.effectClass;

    if (e.chartBuild && e.chartBuild.steps > 0) {
      const mode = e.chartBuild.mode === "series" ? "series" : "category";
      for (let i = 0; i < e.chartBuild.steps; i++) {
        expanded.push({ tgt: spTgtChart(e.id, mode, i), preset, direction, effectClass, wave: (e.wave || 0) + i, isText: false, chartMode: mode });
      }
      continue;
    }
    if (e.paras && e.paras > 1) {
      for (let i = 0; i < e.paras; i++) {
        expanded.push({ tgt: spTgtPara(e.id, i), preset, direction, effectClass, wave: (e.wave || 0) + i, isText: true, para: i, paras: e.paras });
      }
      continue;
    }
    expanded.push({ tgt: spTgt(e.id), preset, direction, effectClass, wave: e.wave, isText: !!e.text });
  }

  const effectPar = (x, nodeType, delay) => {
    const body = effectBody(ids, x.tgt, x.preset, x.direction, conf.duration, x.effectClass);
    const effId = ids.next();
    return (
      `<p:par><p:cTn id="${effId}" presetID="${body.presetID}" presetClass="${body.presetClass}" presetSubtype="${body.sub}" fill="hold" grpId="0" nodeType="${nodeType}">` +
      `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst>` +
      `<p:childTnLst>${body.inner}</p:childTnLst></p:cTn></p:par>`
    );
  };

  let groups;
  if (conf.trigger === "click") {
    groups = expanded.map((x) => ({ entries: [{ x, nodeType: "clickEffect", delay: 0 }] }));
  } else if (conf.trigger === "cascade") {
    groups = [{
      entries: expanded.map((x, i) => ({ x, nodeType: i === 0 ? "clickEffect" : "afterEffect", delay: 0 })),
    }];
  } else {
    groups = [{
      entries: expanded.map((x, i) => ({
        x,
        nodeType: i === 0 ? "clickEffect" : "withEffect",
        delay: (x.wave != null ? x.wave : i) * conf.stagger,
      })),
    }];
  }

  const mainSeqId = ids.next();
  const groupXml = groups
    .map((g) => {
      const clickParId = ids.next();
      const innerParId = ids.next();
      const effects = g.entries.map((e) => effectPar(e.x, e.nodeType, e.delay)).join("");
      return (
        `<p:par><p:cTn id="${clickParId}" fill="hold">` +
        `<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>` +
        `<p:childTnLst><p:par><p:cTn id="${innerParId}" fill="hold">` +
        `<p:stCondLst><p:cond delay="0"/></p:stCondLst>` +
        `<p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`
      );
    })
    .join("");

  // build lists: paragraph builds + chart builds
  const bldParts = [];
  for (const e of animEntries) {
    if (e.chartBuild && e.chartBuild.steps > 0) {
      const mode = e.chartBuild.mode === "series" ? "series" : "category";
      bldParts.push(
        `<p:bldGraphic spid="${e.id}" grpId="0"><p:bldSub><a:bldChart bld="${mode}" animBg="1"/></p:bldSub></p:bldGraphic>`
      );
    } else if (e.text) {
      const build = e.paras && e.paras > 1 ? "p" : "whole";
      bldParts.push(`<p:bldP spid="${e.id}" grpId="0" build="${build}"${build === "p" ? ' animBg="1"' : ""}/>`);
    }
  }

  return (
    `<p:timing><p:tnLst><p:par>` +
    `<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
    `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${mainSeqId}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${groupXml}</p:childTnLst></p:cTn>` +
    `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
    `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>` +
    `</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>` +
    (bldParts.length ? `<p:bldLst>${bldParts.join("")}</p:bldLst>` : "") +
    `</p:timing>`
  );
}

// ---------- injection ----------

/**
 * slideMeta: [{ transition, animation, anim: [{id,text,paras,wave,preset,direction,effectClass,chartBuild}] }]
 * returns new buffer with transitions + timings injected
 */
export function enhancePptx(buffer, slideMeta) {
  const zip = new AdmZip(buffer);
  const entries = zip.getEntries().filter((e) => /^ppt\/slides\/slide\d+\.xml$/.test(e.entryName));
  entries.sort((a, b) => {
    const na = Number(a.entryName.match(/(\d+)/)[1]);
    const nb = Number(b.entryName.match(/(\d+)/)[1]);
    return na - nb;
  });

  entries.forEach((entry, i) => {
    const meta = slideMeta[i] || {};
    let xml = zip.readAsText(entry.entryName);

    // strip anything we might have injected before (idempotent)
    xml = xml.replace(/<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>/g, "");
    xml = xml.replace(/<p:transition[\s\S]*?<\/p:transition>/g, "");
    xml = xml.replace(/<p:transition[^>]*\/>/g, "");
    xml = xml.replace(/<p:timing>[\s\S]*?<\/p:timing>/g, "");

    const validIds = new Set();
    for (const m of xml.matchAll(/<p:cNvPr id="(\d+)"/g)) validIds.add(Number(m[1]));
    const entriesAnim = (meta.anim || []).filter((a) => validIds.has(a.id));

    let trans = transitionXml(meta.transition);
    let timing = timingXml(entriesAnim, meta.animation);
    if (trans && !validXml(trans)) trans = "";
    if (timing && !validXml(timing)) timing = "";
    if (!trans && !timing) return;

    // OOXML child order: cSld -> clrMapOvr -> transition -> timing -> extLst
    let injectAt = -1;
    const extIdx = xml.lastIndexOf("<p:extLst>");
    const clrIdx = xml.lastIndexOf("</p:clrMapOvr>");
    const cSldIdx = xml.lastIndexOf("</p:cSld>");
    if (extIdx !== -1) injectAt = extIdx;
    else if (clrIdx !== -1) injectAt = clrIdx + "</p:clrMapOvr>".length;
    else if (cSldIdx !== -1) injectAt = cSldIdx + "</p:cSld>".length;
    else injectAt = xml.lastIndexOf("</p:sld>");

    let candidate = xml.slice(0, injectAt) + trans + timing + xml.slice(injectAt);
    if (!validXml(candidate)) {
      candidate = xml.slice(0, injectAt) + trans + xml.slice(injectAt);
      if (trans && validXml(candidate)) {
        timing = "";
      } else {
        return; // leave slide as pptxgenjs produced it
      }
    }
    xml = candidate;
    zip.updateFile(entry.entryName, Buffer.from(xml, "utf8"));
  });

  return zip.toBuffer();
}
