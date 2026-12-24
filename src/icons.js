// Stroke-based SVG icon set. No emoji anywhere in this app.
const S = (inner, opts = {}) =>
  `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="${
    opts.sw || 1.8
  }" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;

export const ICONS = {
  logo: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none">
    <rect x="2" y="2" width="20" height="20" rx="5" fill="currentColor" opacity="0.16"/>
    <rect x="2.8" y="2.8" width="18.4" height="18.4" rx="4.4" stroke="currentColor" stroke-width="1.5"/>
    <path d="M7.5 7h6.2l3.3 3.3V17a1.2 1.2 0 0 1-1.2 1.2H7.5A1.2 1.2 0 0 1 6.3 17V8.2A1.2 1.2 0 0 1 7.5 7z" fill="currentColor" opacity="0.9"/>
    <path d="M13.4 7v3.4h3.4" stroke="#0b0d11" stroke-width="1.2"/>
    <path d="M8.8 13.2h6M8.8 15.6h4.2" stroke="#0b0d11" stroke-width="1.3" stroke-linecap="round"/>
  </svg>`,
  plus: S(`<path d="M12 5v14M5 12h14"/>`),
  send: S(`<path d="M12 19V5M5.5 11.5 12 5l6.5 6.5"/>`, { sw: 2.1 }),
  stop: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="currentColor"><rect x="7" y="7" width="10" height="10" rx="1.5"/></svg>`,
  settings: S(`<circle cx="12" cy="12" r="3.1"/><path d="M19.4 13.6a7.7 7.7 0 0 0 0-3.2l2-1.5-2-3.4-2.3 1a7.6 7.6 0 0 0-2.8-1.6L14 2h-4L9.7 4.9a7.6 7.6 0 0 0-2.8 1.6l-2.3-1-2 3.4 2 1.5a7.7 7.7 0 0 0 0 3.2l-2 1.5 2 3.4 2.3-1a7.6 7.6 0 0 0 2.8 1.6L10 22h4l.3-2.9a7.6 7.6 0 0 0 2.8-1.6l2.3 1 2-3.4z"/>`),
  sidebar: S(`<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9.5 4v16"/>`),
  x: S(`<path d="M6 6l12 12M18 6 6 18"/>`, { sw: 2 }),
  check: S(`<path d="M4.5 12.5 9.5 17.5 19.5 7"/>`, { sw: 2.2 }),
  trash: S(`<path d="M4 7h16M9.5 7V5.2A1.2 1.2 0 0 1 10.7 4h2.6a1.2 1.2 0 0 1 1.2 1.2V7M6.5 7l.8 12a1.5 1.5 0 0 0 1.5 1.4h6.4a1.5 1.5 0 0 0 1.5-1.4L17.5 7M10 11v5.5M14 11v5.5"/>`),
  chevron: S(`<path d="M9.5 6.5 15.5 12l-6 5.5"/>`, { sw: 2 }),
  spinner: S(`<path d="M12 3a9 9 0 1 0 9 9" />`),
  cpu: S(`<rect x="6.5" y="6.5" width="11" height="11" rx="1.8"/><rect x="10" y="10" width="4" height="4" rx="0.8"/><path d="M9.5 3.5v3M14.5 3.5v3M9.5 17.5v3M14.5 17.5v3M3.5 9.5h3M3.5 14.5h3M17.5 9.5h3M17.5 14.5h3"/>`),
  download: S(`<path d="M12 4v10.5M7.5 10.5 12 15l4.5-4.5M5 19.5h14"/>`),
  docx: S(`<path d="M6.5 3.5h7.2l4.3 4.3v12.7H6.5z"/><path d="M13.5 3.6V8.2h4.5"/><path d="M9 12.2h6M9 15.2h6M9 18h3.5"/>`),
  pptx: S(`<rect x="3.5" y="4" width="17" height="12" rx="1.6"/><path d="M12 16v3M8.5 21h7"/><path d="M7.5 12.5 10 9.5l2 2 3-4"/>`),
  xlsx: S(`<rect x="3.5" y="4.5" width="17" height="15" rx="1.6"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 4.5v15M15 4.5v15"/>`),
  file: S(`<path d="M6.5 3.5h7.2l4.3 4.3v12.7H6.5z"/><path d="M13.5 3.6V8.2h4.5"/>`),
  folder: S(`<path d="M3.5 6.5A1.5 1.5 0 0 1 5 5h4.2l2 2.5H19a1.5 1.5 0 0 1 1.5 1.5v8A1.5 1.5 0 0 1 19 18.5H5A1.5 1.5 0 0 1 3.5 17z"/>`),
  terminal: S(`<rect x="3" y="4.5" width="18" height="15" rx="2"/><path d="M7.5 9.5 10.5 12l-3 2.5M12.5 15h4"/>`),
  copy: S(`<rect x="8.5" y="8.5" width="11" height="11" rx="1.8"/><path d="M5.5 15V5.8A1.8 1.8 0 0 1 7.3 4h9.2"/>`),
  refresh: S(`<path d="M20 11a8 8 0 1 0-.7 4.5"/><path d="M20 5v6h-6"/>`),
  key: S(`<circle cx="8" cy="12" r="4.2"/><path d="M12.2 12H21M17.5 12v3M20.3 12v2.2"/>`),
  alert: S(`<path d="M12 4 2.8 19.5h18.4z"/><path d="M12 10v4.2M12 16.7v.1"/>`),
  moon: S(`<path d="M20.4 14.2A8.6 8.6 0 0 1 9.8 3.6 8.6 8.6 0 1 0 20.4 14.2z"/>`),
  sun: S(`<circle cx="12" cy="12" r="4.2"/><path d="M12 2.8v2.4M12 18.8v2.4M4.9 4.9l1.7 1.7M17.4 17.4l1.7 1.7M2.8 12h2.4M18.8 12h2.4M4.9 19.1l1.7-1.7M17.4 6.6l1.7-1.7"/>`),
};

export function icon(name, cls) {
  const svg = ICONS[name] || ICONS.file;
  if (cls) return svg.replace("<svg ", `<svg class="${cls}" `);
  return svg;
}

export function fileIcon(name) {
  const n = String(name).toLowerCase();
  if (n.endsWith(".docx") || n.endsWith(".doc")) return "docx";
  if (n.endsWith(".pptx") || n.endsWith(".ppt")) return "pptx";
  if (n.endsWith(".xlsx") || n.endsWith(".xls") || n.endsWith(".csv")) return "xlsx";
  if (n.endsWith("/")) return "folder";
  return "file";
}

export function toolIcon(name) {
  if (name === "create_docx") return "docx";
  if (name === "create_pptx") return "pptx";
  if (name === "create_xlsx") return "xlsx";
  if (name === "run_command") return "terminal";
  if (name === "fs_list") return "folder";
  if (name === "fs_read" || name === "fs_write") return "file";
  return "cpu";
}
