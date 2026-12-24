// OpenAI-compatible chat completions streaming (works for OpenAI and Ollama /v1)
export async function* stream({ baseUrl, apiKey, model, messages, tools, signal, includeUsage }) {
  const url = baseUrl.replace(/\/$/, "") + "/chat/completions";
  const body = {
    model,
    messages,
    tools: tools && tools.length ? tools : undefined,
    stream: true,
  };
  if (includeUsage) body.stream_options = { include_usage: true };

  const res = await fetch(url, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      authorization: "Bearer " + (apiKey || "none"),
    },
    body: JSON.stringify(body),
    signal,
  });
  if (!res.ok) {
    const txt = await res.text().catch(() => "");
    throw new Error("openai " + res.status + ": " + (txt.slice(0, 500) || res.statusText));
  }

  const pending = new Map();
  let finish = null;
  let usage = null;

  for await (const data of sseLines(res.body)) {
    if (data === "[DONE]") break;
    let j;
    try { j = JSON.parse(data); } catch { continue; }
    if (j.usage) usage = j.usage;
    const ch = j.choices && j.choices[0];
    if (!ch) continue;
    const d = ch.delta || {};
    if (d.content) yield { type: "text", delta: d.content };
    if (d.tool_calls) {
      for (const tc of d.tool_calls) {
        const i = tc.index ?? 0;
        let acc = pending.get(i);
        if (!acc) { acc = { id: "", name: "", args: "" }; pending.set(i, acc); }
        if (tc.id) acc.id = tc.id;
        if (tc.function) {
          if (tc.function.name) acc.name += tc.function.name;
          if (tc.function.arguments) acc.args += tc.function.arguments;
        }
      }
    }
    if (ch.finish_reason) finish = ch.finish_reason;
  }

  if (pending.size) {
    const ordered = [...pending.entries()].sort((a, b) => a[0] - b[0]);
    for (const [, acc] of ordered) {
      let args = {};
      try { args = acc.args ? JSON.parse(acc.args) : {}; }
      catch (e) { args = { _raw: acc.args, _parseError: String(e.message || e) }; }
      yield { type: "tool_call", id: acc.id || "call_" + Math.random().toString(36).slice(2, 10), name: acc.name, args };
    }
  }
  if (usage) yield { type: "usage", usage };
  yield { type: "done", finishReason: finish };
}

export async function* sseLines(body) {
  const reader = body.getReader();
  const dec = new TextDecoder();
  let buf = "";
  try {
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
        if (payload) yield payload;
      }
    }
  } finally {
    try { reader.releaseLock(); } catch {}
  }
}
