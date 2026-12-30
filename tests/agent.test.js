const test = require("node:test");
const assert = require("node:assert");
const { runAgent } = require("../public/agent-v6.js");

test("returns content when model has no tool_calls", async () => {
  const messages = [{ role: "user", content: "hi" }];
  const out = await runAgent({
    messages,
    callModel: async () => ({ role: "assistant", content: "halo" }),
    executeTool: async () => { throw new Error("should not run"); },
  });
  assert.equal(out, "halo");
  assert.equal(messages.length, 2);
});

test("executes tool calls and feeds results back", async () => {
  const replies = [
    { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "write_range", arguments: '{"range":"A1","values":[[1]]}' } }] },
    { role: "assistant", content: "selesai" },
  ];
  const seen = [];
  const out = await runAgent({
    messages: [{ role: "user", content: "tulis 1" }],
    callModel: async () => replies.shift(),
    executeTool: async (name, args) => { seen.push([name, args]); return "ok"; },
  });
  assert.equal(out, "selesai");
  assert.deepEqual(seen, [["write_range", { range: "A1", values: [[1]] }]]);
});

test("tool errors become tool result, not crash", async () => {
  const replies = [
    { role: "assistant", content: null, tool_calls: [{ id: "c1", type: "function", function: { name: "read_range", arguments: "{}" } }] },
    { role: "assistant", content: "gagal" },
  ];
  let toolMsg;
  const messages = [{ role: "user", content: "x" }];
  const out = await runAgent({
    messages,
    callModel: async (m) => { if (m.at(-1).role === "tool") toolMsg = m.at(-1); return replies.shift(); },
    executeTool: async () => { throw new Error("bad range"); },
  });
  assert.equal(out, "gagal");
  assert.match(toolMsg.content, /bad range/);
  assert.equal(toolMsg.tool_call_id, "c1");
});

test("stops after maxSteps", async () => {
  const out = await runAgent({
    messages: [],
    maxSteps: 2,
    callModel: async () => ({ role: "assistant", content: null, tool_calls: [{ id: "x", type: "function", function: { name: "t", arguments: "{}" } }] }),
    executeTool: async () => "ok",
  });
  assert.match(out, /langkah/);
});
