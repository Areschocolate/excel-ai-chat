async function runAgent({ messages, callModel, executeTool, maxSteps = 35 }) {
  for (let i = 0; i < maxSteps; i++) {
    const msg = await callModel(messages);
    messages.push(msg);
    if (!msg.tool_calls || !msg.tool_calls.length) return msg.content || "";
    for (const tc of msg.tool_calls) {
      let result;
      try {
        const args = tc.function.arguments ? JSON.parse(tc.function.arguments) : {};
        result = await executeTool(tc.function.name, args);
      } catch (e) {
        result = { error: String((e && e.message) || e) };
      }
      messages.push({ role: "tool", tool_call_id: tc.id, content: typeof result === "string" ? result : JSON.stringify(result) });
    }
  }
  return "Berhenti: terlalu banyak langkah.";
}
if (typeof module !== "undefined") module.exports = { runAgent };
