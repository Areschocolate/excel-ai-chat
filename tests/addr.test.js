const test = require("node:test");
const assert = require("node:assert");
const { addr } = require("../public/excel-tools.js");

test("plain range without sheet stays as-is", () => {
  assert.equal(addr({ range: "A1:B2" }), "A1:B2");
});

test("sheet param quoted, spaces ok", () => {
  assert.equal(addr({ sheet: "MASTER FORMULA", range: "A1:H40" }), "'MASTER FORMULA'!A1:H40");
});

test("unquoted sheet with space in range gets quoted", () => {
  assert.equal(addr({ range: "MASTER FORMULA!A1:H40" }), "'MASTER FORMULA'!A1:H40");
});

test("curly quotes and stray apostrophes normalized", () => {
  assert.equal(addr({ range: "“MASTER FORMULA”!A1:H40" }), "'MASTER FORMULA'!A1:H40");
  assert.equal(addr({ range: "MASTER FORMULA'!A1:H40" }), "'MASTER FORMULA'!A1:H40");
  assert.equal(addr({ range: "'MASTER FORMULA'!A1:H40" }), "'MASTER FORMULA'!A1:H40");
});

test("sheet param overrides sheet embedded in range", () => {
  assert.equal(addr({ sheet: "MASTER FORMULA", range: "Sheet1!A1" }), "'MASTER FORMULA'!A1");
});

test("apostrophe inside sheet name escaped", () => {
  assert.equal(addr({ sheet: "Bob's", range: "A1" }), "'Bob''s'!A1");
});
