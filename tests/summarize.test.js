const test = require("node:test");
const assert = require("node:assert");
const { summarizeRows } = require("../public/excel-tools-v10.js");

test("summarizeRows groups, sums, filters, and sorts topN", () => {
  const rows = [
    ["No Invoice", "Tgl", "Customer", "Kategori", "Sisa Piutang (Rp)", "Bucket Aging"],
    ["INV-1", 46000, "Toko A", "Sembako", 1000000, ">90 Hari"],
    ["INV-2", 46001, "Toko B", "Minuman", 500000, "1-30 Hari"],
    ["INV-3", 46002, "Toko A", "Sembako", 2500000, ">90 Hari"],
    ["INV-4", 46003, "Toko C", "Sembako", 0, "Lunas"],
  ];
  const res = summarizeRows(rows, { groupBy: "Customer", sumCols: ["Sisa Piutang (Rp)"] });
  assert.equal(res.matchedRows, 4);
  assert.equal(res.grandTotal["Sisa Piutang (Rp)"], 4000000);
  assert.equal(res.groups[0].group, "Toko A");
  assert.equal(res.groups[0]["Sisa Piutang (Rp)"], 3500000);
  assert.equal(res.groups[0].count, 2);

  const filtered = summarizeRows(rows, {
    groupBy: "Customer",
    sumCols: ["Sisa Piutang (Rp)"],
    filterCol: "Bucket Aging",
    filterVal: ">90 Hari",
  });
  assert.equal(filtered.matchedRows, 2);
  assert.equal(filtered.grandTotal["Sisa Piutang (Rp)"], 3500000);
});
