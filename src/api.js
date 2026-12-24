async function j(url, opts) {
  const res = await fetch(url, opts);
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || res.statusText || "request failed");
  return data;
}

export const api = {
  config: () => j("/api/config"),
  saveConfig: (providers) =>
    j("/api/config", {
      method: "PUT",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ providers }),
    }),
  sessions: () => j("/api/sessions"),
  createSession: (body = {}) =>
    j("/api/sessions", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(body),
    }),
  session: (id) => j("/api/sessions/" + id),
  deleteSession: (id) => j("/api/sessions/" + id, { method: "DELETE" }),
  stop: (id) => j("/api/sessions/" + id + "/stop", { method: "POST" }),
  files: (id) => j("/api/sessions/" + id + "/files"),
  fileUrl: (id, name) => "/files/" + id + "/" + name.split("/").map(encodeURIComponent).join("/"),
};

/**
 * POST SSE stream. onEvent receives parsed json objects.
 * Returns an AbortController-backed handle.
 */
export function streamMessage(sessionId, body, onEvent) {
  const ac = new AbortController();
  (async () => {
    const res = await fetch("/api/sessions/" + sessionId + "/messages", {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify(body),
      signal: ac.signal,
    });
    if (!res.ok) {
      const d = await res.json().catch(() => ({}));
      throw new Error(d.error || "stream failed: " + res.status);
    }
    const reader = res.body.getReader();
    const dec = new TextDecoder();
    let buf = "";
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buf += dec.decode(value, { stream: true });
      let nl;
      while ((nl = buf.indexOf("\n")) !== -1) {
        const line = buf.slice(0, nl).replace(/\r$/, "");
        buf = buf.slice(nl + 1);
        if (!line.startsWith("data:")) continue;
        const payload = line.slice(5).trim();
        if (!payload) continue;
        let obj;
        try { obj = JSON.parse(payload); } catch { continue; }
        onEvent(obj);
        if (obj.type === "end") return;
      }
    }
  })().catch((e) => {
    if (e.name !== "AbortError") onEvent({ type: "error", message: e.message || String(e) });
    onEvent({ type: "end" });
  });
  return ac;
}
