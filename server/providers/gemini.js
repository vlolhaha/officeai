// Google Gemini streamGenerateContent (SSE) with function calling
export async function* stream({ baseUrl, apiKey, model, contents, systemInstruction, tools, signal }) {
  const url =
    baseUrl.replace(/\/$/, "") +
    "/v1beta/models/" +
    encodeURIComponent(model) +
    ":streamGenerateContent?alt=sse";
  const body = {
    contents,
    systemInstruction: systemInstruction ? { parts: [{ text: systemInstruction }] } : undefined,
    tools: tools && tools.length ? [{ functionDeclarations: tools }] : undefined,
    generationConfig: { temperature: 0.7 },
  };
  const res = await fetch(url, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      "x-goog-api-key": apiKey || "",
    },
    body: JSON.stringify(body),
    signal,
  });
  if (!res.ok) {
    const txt = await res.text().catch(() => "");
    throw new Error("gemini " + res.status + ": " + (txt.slice(0, 500) || res.statusText));
  }

  let callSeq = 0;
  let finish = null;
  let usage = null;

  for await (const data of sseLines(res.body)) {
    let j;
    try { j = JSON.parse(data); } catch { continue; }
    if (j.usageMetadata) usage = j.usageMetadata;
    const cand = j.candidates && j.candidates[0];
    if (!cand) continue;
    if (cand.finishReason) finish = cand.finishReason;
    for (const part of (cand.content && cand.content.parts) || []) {
      if (part.text) yield { type: "text", delta: part.text };
      else if (part.functionCall) {
        callSeq += 1;
        yield {
          type: "tool_call",
          id: "gemini_call_" + callSeq + "_" + Math.random().toString(36).slice(2, 6),
          name: part.functionCall.name,
          args: part.functionCall.args || {},
        };
      }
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
