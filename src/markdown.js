// Minimal safe markdown renderer: escape first, then transform. No innerHTML from raw model text.
function esc(s) {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function inline(s) {
  // code spans first so other rules skip their contents
  const codes = [];
  s = s.replace(/`([^`]+)`/g, (_, c) => {
    codes.push(c);
    return "\u0000C" + (codes.length - 1) + "\u0000";
  });
  s = s.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  s = s.replace(/(^|[^*])\*([^*\n]+)\*/g, "$1<em>$2</em>");
  s = s.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (m, t, u) => {
    if (/^https?:\/\//i.test(u)) return `<a href="${u}" target="_blank" rel="noopener noreferrer">${t}</a>`;
    return m;
  });
  s = s.replace(/\u0000C(\d+)\u0000/g, (_, i) => `<code>${codes[+i]}</code>`);
  return s;
}

export function renderMarkdown(src) {
  if (!src) return "";
  const lines = esc(src).split("\n");
  const out = [];
  let i = 0;
  let list = null; // 'ul' | 'ol'
  let para = [];

  const closeList = () => {
    if (list) { out.push(list === "ul" ? "</ul>" : "</ol>"); list = null; }
  };
  const flushPara = () => {
    if (para.length) { out.push("<p>" + inline(para.join("<br>")) + "</p>"); para = []; }
  };

  while (i < lines.length) {
    const line = lines[i];

    if (line.startsWith("```")) {
      flushPara(); closeList();
      const lang = line.slice(3).trim();
      const buf = [];
      i++;
      while (i < lines.length && !lines[i].startsWith("```")) { buf.push(lines[i]); i++; }
      i++; // closing fence
      out.push(`<pre><code${lang ? ` data-lang="${lang.replace(/[^a-z0-9+-]/gi, "")}"` : ""}>${buf.join("\n")}</code></pre>`);
      continue;
    }

    const h = line.match(/^(#{1,3})\s+(.*)$/);
    if (h) {
      flushPara(); closeList();
      const lvl = h[1].length;
      out.push(`<h${lvl}>${inline(h[2])}</h${lvl}>`);
      i++; continue;
    }

    if (/^\s*([-*_])\1{2,}\s*$/.test(line)) {
      flushPara(); closeList(); out.push("<hr>"); i++; continue;
    }

    const ul = line.match(/^\s*[-*]\s+(.*)$/);
    const ol = line.match(/^\s*\d+[.)]\s+(.*)$/);
    if (ul || ol) {
      flushPara();
      const want = ul ? "ul" : "ol";
      if (list !== want) { closeList(); out.push(want === "ul" ? "<ul>" : "<ol>"); list = want; }
      out.push(`<li>${inline((ul || ol)[1])}</li>`);
      i++; continue;
    }

    if (!line.trim()) { flushPara(); closeList(); i++; continue; }

    closeList();
    para.push(line);
    i++;
  }
  flushPara(); closeList();
  return out.join("\n");
}
