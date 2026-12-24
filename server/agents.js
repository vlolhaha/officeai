import { executeTool, TOOLS } from "./tools/index.js";
import * as openaiProvider from "./providers/openai.js";
import * as claudeProvider from "./providers/claude.js";
import * as geminiProvider from "./providers/gemini.js";
import { workspaceOf, saveSession } from "./store.js";

const SYSTEM = `You are OfficeAI, an autonomous office document agent. You have full control of your session workspace and real tools that produce real Microsoft files.

Capabilities:
- create_docx / create_pptx / create_xlsx build genuine .docx, .pptx, .xlsx files (not text approximations).
- fs_read / fs_write / fs_list manage workspace files.
- run_command runs bash in the workspace for data processing, conversions, python3/node one-liners.

Working rules:
1. Act. When asked to build something, call the right tool immediately - do not ask permission, do not describe what you would do, do it.
2. Build complete, polished deliverables: real content, full sections, coherent structure. Never placeholders like "add content here".
3. Reply in the language the user writes in (Vietnamese user -> Vietnamese reply).
4. Keep chat text short: one short confirmation of what you built and key choices. Details belong in the files.
5. Filenames: lowercase, hyphenated, with the correct extension.
6. If a tool returns an error, read it, fix the spec, retry.
7. You may chain tools freely across many steps until the deliverable is complete and verified (fs_list to confirm).
8. Decks get full PowerPoint behavior: shapes, entrance/exit/emphasis animations, and slide transitions (including modern ones like morph, flip, cube, honeycomb, vortex, ripple). Choose a transition + animation preset that fit the mood (push/wipe for momentum, fade for formal, morph for elegant transitions between similar slides, zoom for launches). Use effectClass: "entr" for elements appearing, "exit" for elements disappearing (useful for before/after slides), "emph" for highlighting (pulse on a key number, spin on a logo). Paragraph builds: bullets animate one-by-one automatically; set animation.trigger to "click" when the speaker wants to advance each point manually. Chart builds: charts animate by category or series automatically. Use rich slide kinds (process, kpi, timeline, quote, compare, chart) instead of plain bullet walls whenever the content fits. Never hand-write OOXML - the tools generate it.`;

function toolDefs() {
  return TOOLS.map((t) => ({ name: t.name, description: t.description, parameters: t.parameters }));
}

// ---------- canonical -> provider formats ----------

function toOpenAiMessages(history) {
  const out = [];
  for (const m of history) {
    if (m.role === "user") out.push({ role: "user", content: m.content });
    else if (m.role === "assistant") {
      const msg = { role: "assistant", content: m.content || (m.toolCalls && m.toolCalls.length ? null : "") };
      if (m.toolCalls && m.toolCalls.length) {
        msg.tool_calls = m.toolCalls.map((c) => ({
          id: c.id,
          type: "function",
          function: { name: c.name, arguments: JSON.stringify(c.args || {}) },
        }));
      }
      out.push(msg);
    } else if (m.role === "tool") {
      out.push({ role: "tool", tool_call_id: m.toolCallId, content: m.content });
    }
  }
  return out;
}

function toClaudeMessages(history) {
  const out = [];
  for (const m of history) {
    if (m.role === "user") out.push({ role: "user", content: [{ type: "text", text: m.content }] });
    else if (m.role === "assistant") {
      const blocks = [];
      if (m.content) blocks.push({ type: "text", text: m.content });
      for (const c of m.toolCalls || []) {
        blocks.push({ type: "tool_use", id: c.id, name: c.name, input: c.args || {} });
      }
      if (!blocks.length) blocks.push({ type: "text", text: "" });
      out.push({ role: "assistant", content: blocks });
    } else if (m.role === "tool") {
      const prev = out[out.length - 1];
      const block = {
        type: "tool_result",
        tool_use_id: m.toolCallId,
        content: m.content,
        is_error: m.ok === false,
      };
      if (prev && prev.role === "user" && Array.isArray(prev.content) && prev.content[0] && prev.content[0]._toolBatch) {
        prev.content.push(block);
      } else {
        out.push({ role: "user", content: [{ _toolBatch: true, ...block }] });
      }
    }
  }
  // strip helper flag
  for (const m of out) {
    if (Array.isArray(m.content)) for (const b of m.content) delete b._toolBatch;
  }
  return out;
}

function toGeminiContents(history) {
  const contents = [];
  for (const m of history) {
    if (m.role === "user") {
      contents.push({ role: "user", parts: [{ text: m.content }] });
    } else if (m.role === "assistant") {
      const parts = [];
      if (m.content) parts.push({ text: m.content });
      for (const c of m.toolCalls || []) {
        parts.push({ functionCall: { name: c.name, args: c.args || {} } });
      }
      if (parts.length) contents.push({ role: "model", parts });
    } else if (m.role === "tool") {
      contents.push({
        role: "user",
        parts: [
          {
            functionResponse: {
              name: m.name,
              response: { output: m.content, ok: m.ok !== false },
            },
          },
        ],
      });
    }
  }
  return contents;
}

function geminiToolDefs() {
  return toolDefs().map((t) => ({
    name: t.name,
    description: t.description,
    parameters: t.parameters,
  }));
}

// ---------- main loop ----------

/**
 * Runs one agent turn. Emits events through onEvent:
 *  {type:"text", delta} | {type:"tool_start", id, name, args} |
 *  {type:"tool_end", id, name, ok, content, files} | {type:"usage", usage} |
 *  {type:"done", stopReason, files} | {type:"error", message}
 */
export async function runTurn({ session, provider, model, userText, onEvent, signal }) {
  const workspace = workspaceOf(session.id);
  const history = session.messages;

  if (userText && userText.trim()) {
    history.push({ role: "user", content: userText.trim() });
  }
  session.provider = provider.id;
  session.model = model;
  if (session.title === "New session" && userText) {
    session.title = userText.trim().replace(/\s+/g, " ").slice(0, 48) + (userText.trim().length > 48 ? "..." : "");
  }
  saveSession(session);

  const maxIter = 24;
  const createdFiles = [];
  let stopReason = "stop";

  try {
    for (let iter = 0; iter < maxIter; iter++) {
      if (signal.aborted) throw new DOMException("aborted", "AbortError");

      const assistant = { role: "assistant", content: "", toolCalls: [] };
      let sawToolCall = false;

      const streamArgs = {
        baseUrl: provider.baseUrl,
        apiKey: resolveKey(provider),
        model,
        signal,
        system: SYSTEM,
      };

      let eventStream;
      if (provider.type === "claude") {
        eventStream = claudeProvider.stream({
          ...streamArgs,
          messages: toClaudeMessages(history),
          tools: toolDefs(),
        });
      } else if (provider.type === "gemini") {
        eventStream = geminiProvider.stream({
          ...streamArgs,
          contents: toGeminiContents(history),
          systemInstruction: SYSTEM,
          tools: geminiToolDefs(),
        });
      } else {
        eventStream = openaiProvider.stream({
          ...streamArgs,
          messages: [{ role: "system", content: SYSTEM }, ...toOpenAiMessages(history)],
          tools: toolDefs().map((t) => ({ type: "function", function: t })),
          includeUsage: !String(provider.baseUrl).includes("11434"),
        });
      }

      for await (const ev of eventStream) {
        if (ev.type === "text") {
          assistant.content += ev.delta;
          onEvent({ type: "text", delta: ev.delta });
        } else if (ev.type === "tool_call") {
          sawToolCall = true;
          assistant.toolCalls.push({ id: ev.id, name: ev.name, args: ev.args });
        } else if (ev.type === "usage") {
          onEvent({ type: "usage", usage: ev.usage });
        } else if (ev.type === "done") {
          stopReason = ev.finishReason || stopReason;
        }
      }

      history.push(assistant);

      if (!sawToolCall) {
        stopReason = "stop";
        break;
      }

      for (const call of assistant.toolCalls) {
        if (signal.aborted) throw new DOMException("aborted", "AbortError");
        onEvent({ type: "tool_start", id: call.id, name: call.name, args: call.args });
        const result = await executeTool(call.name, call.args, { workspace, sessionId: session.id });
        if (result.files && result.files.length) {
          for (const f of result.files) {
            if (!session.files.includes(f)) session.files.push(f);
            if (!createdFiles.includes(f)) createdFiles.push(f);
          }
        }
        onEvent({
          type: "tool_end",
          id: call.id,
          name: call.name,
          ok: result.ok,
          content: result.content,
          files: result.files || [],
        });
        history.push({
          role: "tool",
          toolCallId: call.id,
          name: call.name,
          content: result.content,
          ok: result.ok,
        });
      }

      saveSession(session);
    }
  } catch (e) {
    if (e && (e.name === "AbortError" || signal.aborted)) {
      // keep partial work; trim dangling assistant without tool results is complex - keep as is
      saveSession(session);
      onEvent({ type: "done", stopReason: "aborted", files: createdFiles });
      return { ok: true, aborted: true };
    }
    onEvent({ type: "error", message: e.message || String(e) });
    saveSession(session);
    return { ok: false, error: e.message || String(e) };
  }

  saveSession(session);
  onEvent({ type: "done", stopReason, files: createdFiles });
  return { ok: true, files: createdFiles };
}

export function resolveKey(provider) {
  if (provider.apiKey && provider.apiKey.trim()) return provider.apiKey.trim();
  if (provider.apiKeyEnv && process.env[provider.apiKeyEnv]) return process.env[provider.apiKeyEnv];
  return "";
}
