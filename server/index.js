import express from "express";
import fs from "node:fs";
import fsp from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import {
  listSessions, getSession, createSession, saveSession, deleteSession,
  workspaceOf, listFiles, ROOT,
} from "./store.js";
import { runTurn } from "./agents.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.join(ROOT, "config.json");
const PORT = Number(process.env.PORT || 3100);

const app = express();
app.use(express.json({ limit: "4mb" }));

// ---------- config ----------
function loadConfig() {
  try {
    return JSON.parse(fs.readFileSync(CONFIG_PATH, "utf8"));
  } catch (e) {
    throw new Error("cannot read config.json: " + e.message);
  }
}
function saveConfig(cfg) {
  fs.writeFileSync(CONFIG_PATH, JSON.stringify(cfg, null, 2));
}

app.get("/api/config", (req, res) => {
  const cfg = loadConfig();
  res.json({
    providers: cfg.providers.map((p) => ({
      id: p.id, label: p.label, type: p.type, baseUrl: p.baseUrl,
      hasKey: !!(p.apiKey && p.apiKey.trim()) || !!(p.apiKeyEnv && process.env[p.apiKeyEnv]),
      models: p.models, defaultModel: p.defaultModel,
    })),
    agent: cfg.agent,
  });
});

app.put("/api/config", (req, res) => {
  const cfg = loadConfig();
  const incoming = req.body && req.body.providers;
  if (!Array.isArray(incoming)) return res.status(400).json({ error: "providers array required" });
  for (const ip of incoming) {
    const p = cfg.providers.find((x) => x.id === ip.id);
    if (!p) continue;
    if (typeof ip.label === "string") p.label = ip.label;
    if (typeof ip.baseUrl === "string") p.baseUrl = ip.baseUrl;
    if (typeof ip.apiKey === "string") p.apiKey = ip.apiKey;
    if (Array.isArray(ip.models)) p.models = ip.models.filter((m) => typeof m === "string");
    if (typeof ip.defaultModel === "string") p.defaultModel = ip.defaultModel;
  }
  saveConfig(cfg);
  res.json({ ok: true });
});

// ---------- sessions ----------
app.get("/api/sessions", (req, res) => res.json(listSessions()));

app.post("/api/sessions", (req, res) => {
  const s = createSession(req.body || {});
  res.json(s);
});

app.get("/api/sessions/:id", (req, res) => {
  const s = getSession(req.params.id);
  if (!s) return res.status(404).json({ error: "not found" });
  res.json(s);
});

app.delete("/api/sessions/:id", (req, res) => {
  deleteSession(req.params.id);
  res.json({ ok: true });
});

app.get("/api/sessions/:id/files", (req, res) => {
  const s = getSession(req.params.id);
  if (!s) return res.status(404).json({ error: "not found" });
  res.json(listFiles(req.params.id));
});

// ---------- chat (SSE over POST) ----------
const liveRuns = new Map(); // sessionId -> AbortController

app.post("/api/sessions/:id/messages", async (req, res) => {
  const s = getSession(req.params.id);
  if (!s) return res.status(404).json({ error: "not found" });
  if (liveRuns.has(req.params.id)) return res.status(409).json({ error: "session busy" });

  const { text, providerId, model } = req.body || {};
  if (!text || !text.trim()) return res.status(400).json({ error: "text required" });

  const cfg = loadConfig();
  const provider = cfg.providers.find((p) => p.id === providerId) || cfg.providers[0];
  if (!provider) return res.status(400).json({ error: "no provider configured" });

  res.setHeader("content-type", "text/event-stream");
  res.setHeader("cache-control", "no-cache");
  res.setHeader("connection", "keep-alive");
  res.flushHeaders?.();

  const send = (obj) => {
    try { res.write("data: " + JSON.stringify(obj) + "\n\n"); } catch {}
  };

  const ac = new AbortController();
  liveRuns.set(req.params.id, ac);
  const onClose = () => { ac.abort(); };
  res.on("close", onClose);

  try {
    await runTurn({
      session: s,
      provider,
      model: model || provider.defaultModel,
      userText: text,
      signal: ac.signal,
      onEvent: send,
    });
  } catch (e) {
    send({ type: "error", message: e.message || String(e) });
  } finally {
    liveRuns.delete(req.params.id);
    res.off("close", onClose);
    try { res.write("data: " + JSON.stringify({ type: "end" }) + "\n\n"); res.end(); } catch {}
  }
});

app.post("/api/sessions/:id/stop", (req, res) => {
  const ac = liveRuns.get(req.params.id);
  if (ac) ac.abort();
  res.json({ ok: !!ac });
});

// ---------- file downloads ----------
function safeJoin(base, rel) {
  const abs = path.resolve(base, rel);
  const r = path.relative(base, abs);
  if (r.startsWith("..") || path.isAbsolute(r)) return null;
  return abs;
}

app.get("/files/:id/:name(*)", async (req, res) => {
  const ws = workspaceOf(req.params.id);
  const abs = safeJoin(ws, req.params.name);
  if (!abs || !fs.existsSync(abs)) return res.status(404).send("not found");
  const st = fs.statSync(abs);
  if (st.isDirectory()) return res.status(404).send("not found");
  res.download(abs, path.basename(abs));
});

// ---------- static ----------
const dist = path.join(ROOT, "dist");
if (process.env.NODE_ENV === "production" && fs.existsSync(dist)) {
  app.use(express.static(dist));
  app.get(/^(?!\/(api|files)\/).*/, (req, res) => res.sendFile(path.join(dist, "index.html")));
} else {
  app.get("/", (req, res) => res.send("office-ai api up. UI via vite on :8080"));
}

app.listen(PORT, "0.0.0.0", () => {
  console.log("office-ai api on :" + PORT);
});
