// Anthropic Messages API streaming with native tool use
export async function* stream({ baseUrl, apiKey, model, messages, tools, signal, system }) {
  const url = baseUrl.replace(/\/$/, "") + "/v1/messages";
  const body = {
    model,
    max_tokens: 8192,
    system: system || undefined,
    messages,
    tools: tools && tools.length ? tools : undefined,
    stream: true,
  };
  const res = await fetch(url, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "x-api-key": apiKey || "",
      "anthropic-version": "2023-06-01",
    },
    body: JSON.stringify(body),
    signal,
  });
  if (!res.ok) {
    const txt = await res.text().catch(() => "");
    throw new Error("claude " + res.status + ": " + (txt.slice(0, 500) || res.statusText));
  }

  let currentTool = null;
  let finish = null;
  let usage = null;

  for await (const data of sseLines(res.body)) {
    let j;
    try { j = JSON.parse(data); } catch { continue; }
    switch (j.type) {
      case "content_block_start": {
        const cb = j.content_block;
        if (cb.type === "tool_use") currentTool = { id: cb.id, name: cb.name, json: "" };
        break;
      }
      case "content_block_delta": {
        const d = j.delta;
        if (d.type === "text_delta") yield { type: "text", delta: d.text };
        else if (d.type === "input_json_delta" && currentTool) currentTool.json += d.partial_json;
        break;
      }
      case "content_block_stop": {
        if (currentTool) {
          let args = {};
          try { args = currentTool.json ? JSON.parse(currentTool.json) : {}; }
          catch (e) { args = { _raw: currentTool.json, _parseError: String(e.message || e) }; }
          yield { type: "tool_call", id: currentTool.id, name: currentTool.name, args };
          currentTool = null;
        }
        break;
      }
      case "message_delta": {
        if (j.delta && j.delta.stop_reason) finish = j.delta.stop_reason;
        if (j.usage) usage = { ...(usage || {}), ...j.usage };
        break;
      }
      case "message_start": {
        if (j.message && j.message.usage) usage = j.message.usage;
        break;
      }
      case "error":
        throw new Error("claude stream error: " + JSON.stringify(j.error));
    }
  }
  if (usage) yield { type: "usage", usage };
  yield { type: "done", finishReason: finish };
}

async function* sseLines(body) {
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
