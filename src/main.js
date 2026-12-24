import "./styles.css";
import { icon, fileIcon, toolIcon } from "./icons.js";
import { renderMarkdown } from "./markdown.js";
import { api, streamMessage } from "./api.js";

const $ = (s) => document.querySelector(s);

const state = {
  config: null,
  sessions: [],
  currentId: null,
  session: null,
  streaming: false,
  abort: null,
  live: null, // live assistant block during streaming
};

let EMPTY_TEMPLATE = null;

// ---------- helpers ----------

function hydrateIcons(root = document) {
  root.querySelectorAll("[data-icon]").forEach((el) => {
    if (el.dataset.iconDone) return;
    el.innerHTML = icon(el.dataset.icon);
    el.dataset.iconDone = "1";
  });
}

function relTime(ts) {
  const d = Date.now() - ts;
  const m = Math.floor(d / 60000);
  if (m < 1) return "now";
  if (m < 60) return m + "m";
  const h = Math.floor(m / 60);
  if (h < 24) return h + "h";
  const days = Math.floor(h / 24);
  if (days < 7) return days + "d";
  return new Date(ts).toLocaleDateString();
}

function fmtSize(n) {
  if (n < 1024) return n + " B";
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + " KB";
  return (n / 1024 / 1024).toFixed(1) + " MB";
}

function scrollBottom() {
  const el = $("#messages");
  el.scrollTop = el.scrollHeight;
}

// ---------- model select ----------

function modelKey(providerId, model) {
  return providerId + "::" + model;
}

function populateModelSelect(preferred) {
  const sel = $("#model-select");
  sel.innerHTML = "";
  if (!state.config) return;
  let firstVal = null;
  for (const p of state.config.providers) {
    if (!p.models || !p.models.length) continue;
    const og = document.createElement("optgroup");
    og.label = p.label + (p.hasKey ? "" : " (no key)");
    for (const m of p.models) {
      const o = document.createElement("option");
      o.value = modelKey(p.id, m);
      o.textContent = m;
      og.appendChild(o);
      if (!firstVal) firstVal = o.value;
    }
    sel.appendChild(og);
  }
  const stored = preferred || localStorage.getItem("officeai.model");
  if (stored && [...sel.options].some((o) => o.value === stored)) sel.value = stored;
  else if (firstVal) sel.value = firstVal;
}

function currentModelChoice() {
  const v = $("#model-select").value || "";
  const [providerId, model] = v.split("::");
  return { providerId, model };
}

// ---------- session list ----------

function renderSessionList() {
  const nav = $("#session-list");
  nav.innerHTML = "";
  for (const s of state.sessions) {
    const item = document.createElement("div");
    item.className = "session-item" + (s.id === state.currentId ? " active" : "");
    const title = document.createElement("span");
    title.className = "s-title";
    title.textContent = s.title || "Untitled";
    title.title = s.title || "";
    const del = document.createElement("button");
    del.className = "s-del";
    del.title = "Delete session";
    del.innerHTML = icon("trash");
    del.addEventListener("click", async (e) => {
      e.stopPropagation();
      if (state.streaming && s.id === state.currentId) return;
      await api.deleteSession(s.id);
      state.sessions = state.sessions.filter((x) => x.id !== s.id);
      if (state.currentId === s.id) {
        state.currentId = null;
        state.session = null;
        renderMessages();
        $("#session-title").textContent = "New session";
      }
      renderSessionList();
    });
    item.append(title, del);
    item.addEventListener("click", () => openSession(s.id));
    nav.appendChild(item);
  }
}

async function refreshSessions() {
  try {
    state.sessions = await api.sessions();
    renderSessionList();
    const cur = state.sessions.find((s) => s.id === state.currentId);
    if (cur && cur.title) $("#session-title").textContent = cur.title;
  } catch (e) {
    console.error(e);
  }
}

// ---------- message rendering ----------

function toolSummary(name, args) {
  if (name === "run_command") return (args.command || "").slice(0, 90);
  if (name === "fs_write" || name === "fs_read" || name === "fs_list") return args.path || "";
  if (name === "create_docx" || name === "create_pptx" || name === "create_xlsx") return args.out || "";
  return "";
}

function buildToolCard(toolMsg) {
  const card = document.createElement("div");
  card.className = "tool-card open";
  card.dataset.toolId = toolMsg.id;

  const head = document.createElement("button");
  head.className = "tool-head";
  head.innerHTML =
    `<span class="tool-ico">${icon(toolIcon(toolMsg.name))}</span>` +
    `<span class="tool-name">${toolMsg.name}</span>` +
    `<span class="tool-sub">${toolSummary(toolMsg.name, toolMsg.args || {})}</span>` +
    `<span class="tool-status run">${icon("spinner")}</span>` +
    `<span class="tool-chev">${icon("chevron")}</span>`;
  head.addEventListener("click", () => card.classList.toggle("open"));

  const body = document.createElement("div");
  body.className = "tool-body";
  const inner = document.createElement("div");
  inner.className = "tool-body-inner";
  body.appendChild(inner);

  const argsSec = document.createElement("div");
  argsSec.className = "tool-sec";
  argsSec.innerHTML = `<div class="sec-label">Input</div>`;
  const argsPre = document.createElement("pre");
  argsPre.textContent = JSON.stringify(toolMsg.args || {}, null, 2);
  argsSec.appendChild(argsPre);
  inner.appendChild(argsSec);

  const resSec = document.createElement("div");
  resSec.className = "tool-sec result-sec hidden";
  resSec.innerHTML = `<div class="sec-label">Result</div>`;
  const resPre = document.createElement("pre");
  resSec.appendChild(resPre);
  inner.appendChild(resSec);

  const filesRow = document.createElement("div");
  filesRow.className = "files-row hidden";
  inner.appendChild(filesRow);

  card.append(head, body);
  hydrateIcons(card);

  if (toolMsg.content !== undefined) finalizeToolCard(card, toolMsg);
  return card;
}

function finalizeToolCard(card, toolMsg) {
  card.classList.remove("running");
  card.classList.toggle("failed", toolMsg.ok === false);
  const st = card.querySelector(".tool-status");
  st.className = "tool-status " + (toolMsg.ok === false ? "err" : "ok");
  st.innerHTML = icon(toolMsg.ok === false ? "alert" : "check");

  const resSec = card.querySelector(".result-sec");
  resSec.classList.remove("hidden");
  const resPre = resSec.querySelector("pre");
  resPre.textContent = toolMsg.content || "(no output)";
  resPre.className = toolMsg.ok === false ? "result-err" : "result-ok";

  if (toolMsg.files && toolMsg.files.length) {
    const row = card.querySelector(".files-row");
    row.classList.remove("hidden");
    row.innerHTML = "";
    for (const f of toolMsg.files) {
      const a = document.createElement("a");
      a.className = "file-chip";
      a.href = api.fileUrl(state.currentId, f);
      a.target = "_blank";
      a.rel = "noopener";
      a.innerHTML = icon(fileIcon(f)) + `<span>${f}</span><span class="dl">${icon("download")}</span>`;
      row.appendChild(a);
    }
  }
  if (toolMsg.ok === false) card.classList.add("open");
}

function assistantBlockEl() {
  const wrap = document.createElement("div");
  wrap.className = "msg-assistant";
  const md = document.createElement("div");
  md.className = "md";
  wrap.appendChild(md);
  return wrap;
}

function renderMessages() {
  const msgs = (state.session && state.session.messages) || [];

  if (!msgs.length) {
    let empty = document.getElementById("empty-state");
    if (!empty && EMPTY_TEMPLATE) {
      $("#messages").innerHTML = "";
      $("#messages").insertAdjacentHTML("beforeend", EMPTY_TEMPLATE);
      empty = document.getElementById("empty-state");
      if (empty) {
        hydrateIcons(empty);
        bindSuggestions(empty);
      }
    }
    if (empty) empty.classList.remove("hidden");
    return;
  }

  const col = document.createElement("div");
  col.className = "msg-col";
  const oldEmpty = document.getElementById("empty-state");
  if (oldEmpty) oldEmpty.remove();
  $("#messages").innerHTML = "";
  $("#messages").appendChild(col);

  let currentAssistant = null;
  for (const m of msgs) {
    if (m.role === "user") {
      const el = document.createElement("div");
      el.className = "msg-user";
      el.textContent = m.content;
      col.appendChild(el);
      currentAssistant = null;
    } else if (m.role === "assistant") {
      currentAssistant = assistantBlockEl();
      const md = currentAssistant.querySelector(".md");
      md.innerHTML = renderMarkdown(m.content);
      if (m.toolCalls && m.toolCalls.length) {
        for (const tc of m.toolCalls) {
          const card = buildToolCard({ id: tc.id, name: tc.name, args: tc.args });
          currentAssistant.appendChild(card);
        }
      }
      col.appendChild(currentAssistant);
    } else if (m.role === "tool") {
      if (!currentAssistant) {
        currentAssistant = assistantBlockEl();
        col.appendChild(currentAssistant);
      }
      let card = currentAssistant.querySelector(`[data-tool-id="${CSS.escape(m.toolCallId)}"]`);
      if (!card) {
        card = buildToolCard({ id: m.toolCallId, name: m.name, args: {} });
        currentAssistant.appendChild(card);
      }
      finalizeToolCard(card, { ok: m.ok, content: m.content, files: [] });
      // attach files that belong to this tool from session.files heuristics: skip, chips appear on fresh runs
    }
  }
  scrollBottom();
}

// ---------- streaming ----------

function setStreaming(on) {
  state.streaming = on;
  $("#btn-send").classList.toggle("hidden", on);
  $("#btn-stop").classList.toggle("hidden", !on);
  $("#input").disabled = false;
}

async function send() {
  const input = $("#input");
  const text = input.value.trim();
  if (!text || state.streaming) return;

  const { providerId, model } = currentModelChoice();
  if (!providerId) return;

  if (!state.session) {
    const s = await api.createSession({ provider: providerId, model });
    state.session = s;
    state.currentId = s.id;
    state.sessions.unshift({
      id: s.id, title: s.title, createdAt: s.createdAt, updatedAt: s.updatedAt,
      fileCount: 0, messageCount: 0,
    });
    renderSessionList();
  }

  localStorage.setItem("officeai.model", modelKey(providerId, model));

  // seed DOM with user message even before server roundtrip
  const empty = $("#empty-state");
  if (empty && !empty.classList.contains("hidden")) {
    $("#messages").innerHTML = "";
    empty.classList.add("hidden");
  }
  let col = document.querySelector(".msg-col");
  if (!col) {
    col = document.createElement("div");
    col.className = "msg-col";
    $("#messages").appendChild(col);
  }

  const u = document.createElement("div");
  u.className = "msg-user";
  u.textContent = text;
  col.appendChild(u);

  const a = assistantBlockEl();
  a.querySelector(".md").classList.add("caret");
  col.appendChild(a);
  state.live = { el: a, text: "", md: a.querySelector(".md") };

  input.value = "";
  autoGrow();
  setStreaming(true);
  scrollBottom();

  let mdTimer = 0;
  const flushMd = () => {
    state.live.md.innerHTML = renderMarkdown(state.live.text);
    scrollBottom();
  };

  const sessionId = state.currentId;
  state.abort = streamMessage(
    sessionId,
    { text, providerId, model },
    (ev) => {
      if (!state.live) return;
      if (ev.type === "text") {
        state.live.text += ev.delta;
        const now = performance.now();
        if (now - mdTimer > 60) { mdTimer = now; flushMd(); }
      } else if (ev.type === "tool_start") {
        flushMd();
        state.live.md.classList.remove("caret");
        const card = buildToolCard(ev);
        card.classList.add("running");
        state.live.el.appendChild(card);
        state.live.currentCard = card;
        // text after this tool gets its own block, not appended to pre-tool text
        const nextMd = document.createElement("div");
        nextMd.className = "md";
        nextMd.classList.add("caret");
        state.live.el.appendChild(nextMd);
        state.live.md = nextMd;
        state.live.text = "";
        scrollBottom();
      } else if (ev.type === "tool_end") {
        if (state.live.currentCard && state.live.currentCard.dataset.toolId === ev.id) {
          finalizeToolCard(state.live.currentCard, ev);
        } else {
          const card = buildToolCard(ev);
          state.live.el.appendChild(card);
        }
        state.live.md.classList.add("caret");
        scrollBottom();
      } else if (ev.type === "error") {
        const err = document.createElement("div");
        err.className = "msg-error";
        err.textContent = ev.message;
        state.live.el.appendChild(err);
        scrollBottom();
      } else if (ev.type === "done") {
        flushMd();
        state.live.md.classList.remove("caret");
        state.live = null;
        setStreaming(false);
        refreshSessions();
      } else if (ev.type === "end") {
        if (state.live) {
          flushMd();
          state.live.md.classList.remove("caret");
          state.live = null;
        }
        setStreaming(false);
        refreshSessions();
      }
    }
  );
}

async function stop() {
  if (state.currentId) {
    try { await api.stop(state.currentId); } catch {}
  }
}

// ---------- session open / new ----------

async function openSession(id) {
  if (state.streaming) return;
  try {
    const s = await api.session(id);
    state.session = s;
    state.currentId = id;
    $("#session-title").textContent = s.title || "Untitled";
    if (s.provider && s.model) {
      const k = modelKey(s.provider, s.model);
      const sel = $("#model-select");
      if ([...sel.options].some((o) => o.value === k)) sel.value = k;
    }
    renderMessages();
    renderSessionList();
  } catch (e) {
    console.error(e);
  }
}

async function newSession() {
  if (state.streaming) return;
  state.session = null;
  state.currentId = null;
  $("#session-title").textContent = "New session";
  renderMessages();
  renderSessionList();
  $("#input").focus();
}

// ---------- settings modal ----------

function renderSettings() {
  const body = $("#settings-body");
  body.innerHTML = "";
  for (const p of state.config.providers) {
    const card = document.createElement("div");
    card.className = "prov-card";
    card.dataset.provider = p.id;
    card.innerHTML = `
      <div class="prov-head">
        <strong>${p.label}</strong>
        <span class="prov-type">${p.type}</span>
        <span class="prov-key-status ${p.hasKey ? "has" : "no"}">
          ${icon(p.hasKey ? "check" : "alert")} ${p.hasKey ? "key ready" : "no key"}
        </span>
      </div>
      <div class="prov-grid">
        <div class="field"><label>Label</label><input data-f="label" value="${escapeAttr(p.label)}"></div>
        <div class="field"><label>Default model</label><input data-f="defaultModel" value="${escapeAttr(p.defaultModel || "")}"></div>
        <div class="field full"><label>Base URL</label><input data-f="baseUrl" value="${escapeAttr(p.baseUrl || "")}"></div>
        <div class="field full"><label>API key ${p.apiKeyEnv ? "(env: " + p.apiKeyEnv + ")" : ""} — leave blank to keep current</label>
          <input data-f="apiKey" type="password" placeholder="${p.hasKey ? "configured" : "paste key"}" value=""></div>
        <div class="field full"><label>Models (one per line)</label>
          <textarea data-f="models" rows="3">${(p.models || []).join("\n")}</textarea></div>
      </div>`;
    body.appendChild(card);
  }
  hydrateIcons(body);
}

function escapeAttr(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
}

async function saveSettings() {
  const providers = [];
  document.querySelectorAll(".prov-card").forEach((card) => {
    const f = (n) => card.querySelector(`[data-f="${n}"]`);
    const models = f("models").value.split("\n").map((s) => s.trim()).filter(Boolean);
    providers.push({
      id: card.dataset.provider,
      label: f("label").value.trim(),
      baseUrl: f("baseUrl").value.trim(),
      apiKey: f("apiKey").value,
      defaultModel: f("defaultModel").value.trim(),
      models,
    });
  });
  await api.saveConfig(providers);
  state.config = await api.config();
  populateModelSelect();
  $("#settings-modal").classList.add("hidden");
}

// ---------- composer ----------

function autoGrow() {
  const el = $("#input");
  el.style.height = "auto";
  el.style.height = Math.min(el.scrollHeight, 200) + "px";
}

function bindSuggestions(root) {
  (root || document).querySelectorAll(".suggestion").forEach((btn) => {
    if (btn.dataset.bound) return;
    btn.dataset.bound = "1";
    btn.addEventListener("click", () => {
      const input = $("#input");
      input.value = btn.dataset.prompt;
      autoGrow();
      send();
    });
  });
}

// ---------- boot ----------

function setTheme(name) {
  document.documentElement.dataset.theme = name === "light" ? "light" : "dark";
}

async function boot() {
  hydrateIcons();

  // theme: saved choice > system preference > dark
  const savedTheme = localStorage.getItem("officeai.theme");
  const sysLight = window.matchMedia && window.matchMedia("(prefers-color-scheme: light)").matches;
  setTheme(savedTheme || (sysLight ? "light" : "dark"));
  $("#btn-theme").addEventListener("click", () => {
    const next = document.documentElement.dataset.theme === "light" ? "dark" : "light";
    setTheme(next);
    localStorage.setItem("officeai.theme", next);
  });

  state.config = await api.config();
  populateModelSelect();

  $("#btn-new").addEventListener("click", newSession);
  $("#btn-settings").addEventListener("click", () => {
    renderSettings();
    $("#settings-modal").classList.remove("hidden");
  });
  $("#btn-settings-close").addEventListener("click", () => $("#settings-modal").classList.add("hidden"));
  $("#btn-settings-save").addEventListener("click", () => saveSettings().catch((e) => alert(e.message)));
  $("#settings-modal").addEventListener("click", (e) => {
    if (e.target.id === "settings-modal") $("#settings-modal").classList.add("hidden");
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") $("#settings-modal").classList.add("hidden");
  });

  $("#btn-sidebar").addEventListener("click", () => $("#sidebar").classList.toggle("collapsed"));
  $("#btn-send").addEventListener("click", send);
  $("#btn-stop").addEventListener("click", stop);
  $("#model-select").addEventListener("change", () => {
    localStorage.setItem("officeai.model", $("#model-select").value);
  });

  const input = $("#input");
  input.addEventListener("input", autoGrow);
  input.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      send();
    }
  });

  const emptyEl = document.getElementById("empty-state");
  if (emptyEl) EMPTY_TEMPLATE = emptyEl.outerHTML;
  bindSuggestions(document);

  await refreshSessions();
  // open most recent session
  if (state.sessions.length) await openSession(state.sessions[0].id);
  else renderMessages();

  input.focus();
}

boot().catch((e) => {
  console.error(e);
  document.body.insertAdjacentHTML(
    "beforeend",
    `<div class="msg-error" style="position:fixed;bottom:20px;left:20px;right:20px;z-index:99">boot failed: ${String(
      e.message || e
    )}</div>`
  );
});
