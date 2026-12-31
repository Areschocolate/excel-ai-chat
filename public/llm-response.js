// Parse /chat/completions response: dukung JSON biasa maupun SSE streaming (text/event-stream)
// agar tidak pernah gagal bila upstream mengabaikan stream:false (mis. 9router fallback ke antigravity/gemini).
function parseChatResponse(text) {
  const trimmed = String(text || "").trim();
  if (!trimmed) throw new Error("Respons API kosong.");

  if (!/^data:/m.test(trimmed)) {
    const data = JSON.parse(trimmed);
    if (data && data.error) {
      throw new Error(typeof data.error === "string" ? data.error : data.error.message || JSON.stringify(data.error));
    }
    const msg = data && data.choices && data.choices[0] && data.choices[0].message;
    if (!msg || typeof msg !== "object") throw new Error("Respons API tidak berisi choices[0].message");
    return normalizeAssistantMessage(msg);
  }

  let content = "";
  let reasoning = "";
  const callsByIdx = new Map();
  let sawChunk = false;

  for (const line of trimmed.split(/\r?\n/)) {
    if (!line.startsWith("data:")) continue;
    const raw = line.slice(5).trim();
    if (!raw || raw === "[DONE]") continue;
    let chunk;
    try { chunk = JSON.parse(raw); } catch { continue; }
    if (chunk && chunk.error) {
      throw new Error(typeof chunk.error === "string" ? chunk.error : chunk.error.message || JSON.stringify(chunk.error));
    }
    sawChunk = true;
    const delta = chunk && chunk.choices && chunk.choices[0] && chunk.choices[0].delta;
    if (!delta) continue;
    if (typeof delta.content === "string") content += delta.content;
    if (typeof delta.reasoning_content === "string") reasoning += delta.reasoning_content;
    if (Array.isArray(delta.tool_calls)) {
      for (const tc of delta.tool_calls) {
        const idx = tc.index != null ? tc.index : 0;
        let cur = callsByIdx.get(idx);
        if (!cur) {
          cur = { id: tc.id || ("call_" + idx), type: "function", function: { name: "", arguments: "" } };
          callsByIdx.set(idx, cur);
        }
        if (tc.id) cur.id = tc.id;
        if (tc.function && tc.function.name) cur.function.name += tc.function.name;
        if (tc.function && tc.function.arguments !== undefined) {
          cur.function.arguments += typeof tc.function.arguments === "string"
            ? tc.function.arguments
            : JSON.stringify(tc.function.arguments);
        }
      }
    }
  }

  if (!sawChunk) throw new Error("Respons SSE tidak valid.");
  const toolCalls = Array.from(callsByIdx.values());
  const msg = { role: "assistant", content: content || (toolCalls.length ? null : reasoning) };
  if (toolCalls.length) msg.tool_calls = toolCalls;
  return normalizeAssistantMessage(msg);
}

function normalizeAssistantMessage(msg) {
  const out = { role: "assistant", content: msg.content ?? null };
  if (Array.isArray(msg.tool_calls) && msg.tool_calls.length) {
    out.tool_calls = msg.tool_calls.map((tc, i) => ({
      id: tc.id || ("call_" + i),
      type: "function",
      function: {
        name: tc.function && tc.function.name ? String(tc.function.name) : "",
        arguments: tc.function && tc.function.arguments !== undefined
          ? (typeof tc.function.arguments === "string" ? tc.function.arguments : JSON.stringify(tc.function.arguments))
          : "{}",
      },
    }));
  }
  return out;
}

if (typeof module !== "undefined") module.exports = { parseChatResponse, normalizeAssistantMessage };
