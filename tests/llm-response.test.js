const test = require("node:test");
const assert = require("node:assert");
const { parseChatResponse } = require("../public/llm-response.js");

test("parses standard JSON chat completion", () => {
  const raw = JSON.stringify({ choices: [{ message: { role: "assistant", content: "ok" } }] });
  assert.deepEqual(parseChatResponse(raw), { role: "assistant", content: "ok" });
});

test("parses SSE text/event-stream content chunks", () => {
  const sse = [
    'data: {"choices":[{"index":0,"delta":{"role":"assistant"}}]}',
    'data: {"choices":[{"index":0,"delta":{"content":"Halo "}}]}',
    'data: {"choices":[{"index":0,"delta":{"content":"dunia"}}]}',
    'data: [DONE]',
  ].join("\n\n");
  assert.deepEqual(parseChatResponse(sse), { role: "assistant", content: "Halo dunia" });
});

test("parses SSE streamed tool_calls across chunks", () => {
  const sse = [
    'data: {"choices":[{"index":0,"delta":{"role":"assistant"}}]}',
    'data: {"choices":[{"index":0,"delta":{"tool_calls":[{"id":"c1","index":0,"type":"function","function":{"name":"list_sheets","arguments":"{"}}]}}]}',
    'data: {"choices":[{"index":0,"delta":{"tool_calls":[{"index":0,"function":{"arguments":"}"}}]}}]}',
    'data: {"choices":[{"index":0,"delta":{},"finish_reason":"tool_calls"}]}',
    'data: [DONE]',
  ].join("\n");
  const msg = parseChatResponse(sse);
  assert.equal(msg.role, "assistant");
  assert.equal(msg.tool_calls.length, 1);
  assert.equal(msg.tool_calls[0].id, "c1");
  assert.equal(msg.tool_calls[0].function.name, "list_sheets");
  assert.equal(msg.tool_calls[0].function.arguments, "{}");
});

test("throws upstream error from JSON or SSE", () => {
  assert.throws(() => parseChatResponse('{"error":{"message":"rate limit"}}'), /rate limit/);
  assert.throws(() => parseChatResponse('data: {"error":{"message":"bad key"}}'), /bad key/);
});
