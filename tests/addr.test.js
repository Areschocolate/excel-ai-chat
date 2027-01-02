const test = require("node:test");
const assert = require("node:assert");
const { parse } = require("../public/excel-tools-v10.js");

test("plain range, no sheet", () => {
  assert.deepEqual(parse({ range: "A1:B2" }), { sheet: "", range: "A1:B2" });
});

test("sheet param separated", () => {
  assert.deepEqual(parse({ sheet: "MASTER FORMULA", range: "A1:H40" }), { sheet: "MASTER FORMULA", range: "A1:H40" });
});

test("sheet embedded in range gets split", () => {
  assert.deepEqual(parse({ range: "MASTER FORMULA!A1:H40" }), { sheet: "MASTER FORMULA", range: "A1:H40" });
});

test("curly quotes and stray apostrophes normalized", () => {
  assert.deepEqual(parse({ range: "“MASTER FORMULA”!A1:H40" }), { sheet: "MASTER FORMULA", range: "A1:H40" });
  assert.deepEqual(parse({ range: "MASTER FORMULA'!A1:H40" }), { sheet: "MASTER FORMULA", range: "A1:H40" });
  assert.deepEqual(parse({ range: "'MASTER FORMULA'!A1:H40" }), { sheet: "MASTER FORMULA", range: "A1:H40" });
});

test("sheet param overrides sheet embedded in range", () => {
  assert.deepEqual(parse({ sheet: "MASTER FORMULA", range: "Sheet1!A1" }), { sheet: "MASTER FORMULA", range: "A1" });
});

test("apostrophe inside sheet name preserved", () => {
  assert.deepEqual(parse({ sheet: "Bob's", range: "A1" }), { sheet: "Bob's", range: "A1" });
});
