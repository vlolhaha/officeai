import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
export const ROOT = path.resolve(__dirname, "..");
export const SESSIONS_DIR = path.join(ROOT, "sessions");
export const WORKSPACE_DIR = path.join(ROOT, "workspace");

fs.mkdirSync(SESSIONS_DIR, { recursive: true });
fs.mkdirSync(WORKSPACE_DIR, { recursive: true });

const memory = new Map();

function fileOf(id) {
  return path.join(SESSIONS_DIR, `${id}.json`);
}

export function workspaceOf(id) {
  const dir = path.join(WORKSPACE_DIR, id);
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

export function listSessions() {
  const out = [];
  for (const f of fs.readdirSync(SESSIONS_DIR)) {
    if (!f.endsWith(".json")) continue;
    try {
      const s = JSON.parse(fs.readFileSync(path.join(SESSIONS_DIR, f), "utf8"));
      out.push({
        id: s.id,
        title: s.title,
        createdAt: s.createdAt,
        updatedAt: s.updatedAt,
        provider: s.provider,
        model: s.model,
        fileCount: (s.files || []).length,
        messageCount: (s.messages || []).length,
      });
    } catch {
      /* skip corrupt */
    }
  }
  out.sort((a, b) => b.updatedAt - a.updatedAt);
  return out;
}

export function getSession(id) {
  if (memory.has(id)) return memory.get(id);
  const f = fileOf(id);
  if (!fs.existsSync(f)) return null;
  const s = JSON.parse(fs.readFileSync(f, "utf8"));
  memory.set(id, s);
  return s;
}

export function createSession({ provider, model } = {}) {
  const id = crypto.randomBytes(8).toString("hex");
  const now = Date.now();
  const s = {
    id,
    title: "New session",
    createdAt: now,
    updatedAt: now,
    provider: provider || null,
    model: model || null,
    messages: [],
    files: [],
  };
  memory.set(id, s);
  persist(s);
  workspaceOf(id);
  return s;
}

export function saveSession(s) {
  s.updatedAt = Date.now();
  memory.set(s.id, s);
  persist(s);
  return s;
}

function persist(s) {
  const tmp = fileOf(s.id) + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(s));
  fs.renameSync(tmp, fileOf(s.id));
}

export function deleteSession(id) {
  memory.delete(id);
  const f = fileOf(id);
  if (fs.existsSync(f)) fs.unlinkSync(f);
  const ws = path.join(WORKSPACE_DIR, id);
  if (fs.existsSync(ws)) fs.rmSync(ws, { recursive: true, force: true });
  return true;
}

/** Guard every agent path inside its session workspace. */
export function resolveInWorkspace(workspace, rel) {
  const target = path.resolve(workspace, rel || ".");
  const relCheck = path.relative(workspace, target);
  if (relCheck.startsWith("..") || path.isAbsolute(relCheck)) {
    throw new Error(`path escapes workspace: ${rel}`);
  }
  return target;
}

export function listFiles(id) {
  const ws = workspaceOf(id);
  const out = [];
  const walk = (dir, prefix) => {
    for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
      const rel = prefix ? `${prefix}/${e.name}` : e.name;
      if (e.isDirectory()) walk(path.join(dir, e.name), rel);
      else {
        const st = fs.statSync(path.join(dir, e.name));
        out.push({ name: rel, size: st.size, mtime: st.mtimeMs });
      }
    }
  };
  walk(ws, "");
  out.sort((a, b) => b.mtime - a.mtime);
  return out;
}
