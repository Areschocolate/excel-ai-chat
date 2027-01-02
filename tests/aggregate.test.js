const test = require("node:test");
const assert = require("node:assert");
const { normArmada, classifyDelivery, aggregateSheets } = require("../public/excel-tools-v10.js");

test("normalizes fleet plate spacing and case", () => {
  assert.equal(normArmada("W 8843DX"), "W 8843 DX");
  assert.equal(normArmada("W8680 D"), "W 8680 D");
  assert.equal(normArmada(" w  8328  l "), "W 8328 L");
});

test("classifies delivery type typos consistently", () => {
  assert.equal(classifyDelivery("Penerima langsung").group, "Penerima Langsung");
  assert.equal(classifyDelivery("Via ekspeidisi (Niaga)").group, "Via Ekspedisi");
  assert.equal(classifyDelivery("Via ekspeidisi (Niaga)").detail, "Niaga");
  assert.equal(classifyDelivery("Kirim ke gudang AH logistik").group, "Via Ekspedisi");
});

test("aggregates multi-sheet rows and ignores footer totals and #DIV/0!", () => {
  const wb = {
    "Januari 2026": [
      ["No", "Tgl Kirim", "Nama Customer", "Tipe Pengiriman", "Qty Kirim (ctn)", "Rupiah", "Biaya/ctn", "PIC"],
      [1, 46024, "Karunia", "Penerima langsung", 100, 10000, 100, "W 8328 L"],
      [2, 46025, "Hakiki", "Via eksepedisi (APM)", 50, 10000, 200, "W 8843DX"],
      ["", "", "", "", 150, 20000, 133.3, 2],
    ],
    "Februari 2026": [
      ["No", "Tgl Kirim", "Nama Customer", "Tipe Pengiriman", "Qty Kirim (ctn)", "Rupiah", "Biaya/ctn", "PIC"],
      [1, 46055, "Karunia", "Penerima Langsung", 0, 0, "#DIV/0!", "W 8328 L"],
      [2, 46056, "Shine", "Penerima langsung", 10, 10000, 1000, "W 8328 L"],
    ],
  };
  const res = aggregateSheets(wb);
  assert.equal(res.summary.sheets, 2);
  assert.equal(res.summary.totalTrx, 4);
  assert.equal(res.summary.totalQty, 160);
  assert.equal(res.summary.totalRp, 30000);
  assert.equal(res.byArmada[0].key, "W 8328 L");
  assert.equal(res.byArmada[0].rp, 20000);
  assert.equal(res.byArmada[1].key, "W 8843 DX");
  assert.equal(res.byDeliveryGroup.find((g) => g.key === "Via Ekspedisi").rp, 10000);
  assert.equal(res.anomalyCount, 2);
});
