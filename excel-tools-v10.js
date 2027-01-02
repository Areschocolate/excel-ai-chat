const TOOL_SCHEMAS = [
  { type: "function", function: { name: "list_sheets", description: "Daftar nama semua worksheet dan ukuran (baris x kolom) di workbook aktif.", parameters: { type: "object", properties: {}, additionalProperties: false } } },
  { type: "function", function: { name: "read_workbook", description: "Baca isi beberapa worksheet sekaligus (cocok untuk sheet kecil/ringkasan). Jika >300 baris per sheet akan dipotong.", parameters: { type: "object", properties: { sheets: { type: "array", items: { type: "string" }, description: "Daftar nama sheet; kosongkan untuk membaca semua sheet." }, maxRowsPerSheet: { type: "integer", description: "Batas baris per sheet (default 200)." } }, additionalProperties: false } } },
  { type: "function", function: { name: "aggregate_workbook", description: "Hitung agregasi eksak untuk workbook transaksi multi-sheet format ongkos kuli (kolom No, Customer, Tipe Pengiriman, Qty, Rupiah, PIC).", parameters: { type: "object", properties: { sheets: { type: "array", items: { type: "string" }, description: "Daftar sheet; kosongkan untuk semua sheet selain Dashboard." }, groupCols: { type: "array", items: { type: "string" }, description: "Opsional nama kolom kategori tambahan." } }, additionalProperties: false } } },
  { type: "function", function: { name: "summarize_table", description: "Agregasi generik di sisi Excel (JS lokal, 0 halusinasi, 1 langkah) untuk sheet tabel BESAR (ribuan baris seperti Buku_Piutang, Buku_Hutang, Mutasi_Pembayaran). Hitung SUM & COUNT beberapa kolom angka yang dikelompokkan per groupBy (1 kolom teks), plus total keseluruhan.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Nama worksheet sumber." }, groupBy: { type: "string", description: "Nama kolom (persis atau sebagian) untuk pengelompokan, mis. 'Bucket Aging', 'Kategori', 'Nama Customer', 'Nama Supplier', 'Status Bayar', 'Jenis Arus', 'Wilayah', 'Salesman PIC'." }, sumCols: { type: "array", items: { type: "string" }, description: "Kolom angka yang dijumlahkan, mis. ['Sisa Piutang (Rp)', 'Terbayar (Rp)', 'PPN + Total Tagihan (Rp)']. Kosongkan untuk otomatis jumlahkan semua kolom angka." }, filterCol: { type: "string", description: "Opsional nama kolom filter, mis. 'Status Bayar' atau 'Bucket Aging'." }, filterVal: { type: "string", description: "Opsional nilai filter yang dicocokkan (case-insensitive substring/persis)." }, topN: { type: "integer", description: "Maksimal grup teratas urut nilai terbesar (default 30)." } }, required: ["sheet", "groupBy"], additionalProperties: false } } },
  { type: "function", function: { name: "read_used_range", description: "Baca isi sel terpakai (getUsedRange) dari satu worksheet.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Nama worksheet persis seperti dari list_sheets (opsional; default sheet aktif)." }, maxRows: { type: "integer", description: "Batas baris maksimal (default 500)." } }, additionalProperties: false } } },
  { type: "function", function: { name: "read_range", description: "Baca nilai sebuah range A1. Kirim nama sheet di parameter 'sheet' dan range tanpa nama sheet, mis. sheet='Dashboard_Eksekutif', range='A1:E25'.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Nama worksheet persis seperti dari list_sheets (opsional; default sheet aktif)." }, range: { type: "string", description: "Range A1 tanpa nama sheet, mis. 'A1:H40'." } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "write_range", description: "Tulis array 2D nilai atau formula (=SUM(...), =SUMIF(...)) ke range mulai dari sel kiri-atas. Range boleh satu sel; array di-resize otomatis.", parameters: { type: "object", properties: { sheet: { type: "string" }, range: { type: "string", description: "Range A1 tanpa nama sheet, mis. 'A1'." }, values: { type: "array", items: { type: "array", items: {} } } }, required: ["range", "values"], additionalProperties: false } } },
  { type: "function", function: { name: "format_range", description: "Format range: bold, numberFormat (mis. '#,##0' atau 'yyyy-mm-dd'), fillColor & fontColor hex, autofit kolom.", parameters: { type: "object", properties: { sheet: { type: "string" }, range: { type: "string" }, bold: { type: "boolean" }, numberFormat: { type: "string" }, fillColor: { type: "string" }, fontColor: { type: "string" }, autofit: { type: "boolean" } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "add_sheet", description: "Tambah worksheet baru (atau pakai ulang bila sudah ada jika replace=true).", parameters: { type: "object", properties: { name: { type: "string" }, replace: { type: "boolean", description: "Jika true dan sheet sudah ada, hapus isi + chart lamanya." } }, required: ["name"], additionalProperties: false } } },
  { type: "function", function: { name: "create_chart", description: "Buat diagram/chart Excel dari range tabel (kolom pertama label, kolom lain seri angka). Jenis: ColumnClustered, Line, LineMarkers, Pie, BarClustered, Area.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Sheet tujuan tempat data & chart berada." }, range: { type: "string", description: "Range data tabel termasuk header, mis. 'A5:D17'." }, chartType: { type: "string", description: "ColumnClustered | Line | LineMarkers | Pie | BarClustered | Area" }, title: { type: "string" }, topLeftCell: { type: "string", description: "Posisi sel kiri-atas chart, mis. 'G4'." }, width: { type: "number" }, height: { type: "number" } }, required: ["range", "chartType"], additionalProperties: false } } },
];

function parse(args) {
  let r = String(args.range || "").replace(/[“”‘’]/g, "'").trim();
  const bang = r.lastIndexOf("!");
  let sheet = bang >= 0 ? r.slice(0, bang).replace(/^'+|'+$/g, "").replace(/''/g, "'") : "";
  if (bang >= 0) r = r.slice(bang + 1);
  if (args.sheet) sheet = String(args.sheet).replace(/^'+|'+$/g, "");
  return { sheet, range: r.replace(/^'+|'+$/g, "") };
}

function sheetOf(ctx, sheetName) {
  const s = sheetName ? String(sheetName).replace(/^'+|'+$/g, "") : "";
  return s ? ctx.workbook.worksheets.getItem(s) : ctx.workbook.worksheets.getActiveWorksheet();
}

function rangeOf(ctx, args) {
  const { sheet, range } = parse(args);
  return sheetOf(ctx, sheet).getRange(range);
}

function resolveChartType(raw) {
  const k = String(raw || "ColumnClustered").trim().toLowerCase();
  const map = {
    column: "ColumnClustered", columnclustered: "ColumnClustered", bar: "BarClustered",
    barclustered: "BarClustered", line: "LineMarkers", linemarkers: "LineMarkers",
    pie: "Pie", area: "Area", doughnut: "Doughnut",
  };
  return map[k] || raw;
}

function normArmada(v) {
  return String(v || "").trim().replace(/\s+/g, " ")
    .replace(/^([A-Za-z]+)\s*(\d+)\s*([A-Za-z]+)$/, "$1 $2 $3")
    .toUpperCase();
}

function classifyDelivery(v) {
  const raw = String(v || "").trim().replace(/\s+/g, " ");
  const low = raw.toLowerCase();
  if (!raw) return { group: "(Kosong)", detail: "(Kosong)" };
  if (low.includes("langsung")) return { group: "Penerima Langsung", detail: "Penerima Langsung" };
  if (/eksp[aeiuo]*d|eksep|gudang|logistik|transporter|nusantara|karya anug|apm|surya|ras |tpill|ckl|klns|smt|mawar|total|citra/i.test(low)) {
    const m = raw.match(/\(([^)]+)\)/);
    return { group: "Via Ekspedisi", detail: m ? m[1].trim() : raw };
  }
  return { group: "Lainnya / Khusus", detail: raw };
}

function numVal(v) {
  if (typeof v === "number") return Number.isFinite(v) ? v : NaN;
  const s = String(v || "").trim();
  if (!s || s.startsWith("#")) return NaN;
  const n = Number(s.replace(/,/g, ""));
  return Number.isFinite(n) ? n : NaN;
}

function matchCol(headers, name) {
  const q = String(name || "").trim().toLowerCase();
  if (!q) return -1;
  let i = headers.findIndex((h) => h.toLowerCase() === q);
  if (i >= 0) return i;
  i = headers.findIndex((h) => h.toLowerCase().includes(q));
  return i;
}

function summarizeRows(rows, { groupBy, sumCols, filterCol, filterVal, topN = 30 }) {
  if (!Array.isArray(rows) || rows.length < 2) throw new Error("Tabel kosong atau hanya header.");
  const headers = rows[0].map((h) => String(h || "").trim());
  const gIdx = matchCol(headers, groupBy);
  if (gIdx < 0) throw new Error(`Kolom '${groupBy}' tidak ditemukan. Kolom tersedia: ${headers.join(", ")}`);

  let fIdx = -1;
  const fNeed = filterVal !== undefined && filterVal !== null ? String(filterVal).trim().toLowerCase() : "";
  if (filterCol) {
    fIdx = matchCol(headers, filterCol);
    if (fIdx < 0) throw new Error(`Kolom filter '${filterCol}' tidak ditemukan.`);
  }

  let sIdxs = [];
  if (Array.isArray(sumCols) && sumCols.length) {
    for (const sc of sumCols) {
      const i = matchCol(headers, sc);
      if (i < 0) throw new Error(`Kolom sum '${sc}' tidak ditemukan. Kolom tersedia: ${headers.join(", ")}`);
      sIdxs.push(i);
    }
  } else {
    for (let j = 0; j < headers.length; j++) {
      if (j === gIdx) continue;
      if (typeof rows[1][j] === "number" && !/tgl|tanggal|date|top|kode|no\b/i.test(headers[j])) sIdxs.push(j);
    }
  }

  const groups = new Map();
  const grand = Object.fromEntries(sIdxs.map((i) => [headers[i], 0]));
  let matchedRows = 0;

  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    if (!row || row.every((v) => v === "" || v === null || v === undefined)) continue;
    if (fIdx >= 0) {
      const fv = String(row[fIdx] ?? "").trim().toLowerCase();
      if (fv !== fNeed && !fv.includes(fNeed)) continue;
    }
    matchedRows++;
    const key = String(row[gIdx] ?? "").trim() || "(Kosong)";
    let g = groups.get(key);
    if (!g) {
      g = { group: key, count: 0 };
      for (const i of sIdxs) g[headers[i]] = 0;
      groups.set(key, g);
    }
    g.count += 1;
    for (const i of sIdxs) {
      const n = numVal(row[i]);
      if (Number.isFinite(n)) {
        g[headers[i]] += n;
        grand[headers[i]] += n;
      }
    }
  }

  const sortKey = sIdxs.length ? headers[sIdxs[0]] : null;
  const list = Array.from(groups.values()).sort((a, b) => sortKey ? b[sortKey] - a[sortKey] : b.count - a.count);
  const limit = topN > 0 ? topN : 30;
  return {
    totalRows: rows.length - 1,
    matchedRows,
    groupCount: list.length,
    grandTotal: grand,
    groups: list.slice(0, limit),
  };
}

function aggregateSheets(sheetsData) {
  const monthly = [];
  const byArmada = new Map();
  const byArmadaMonth = new Map();
  const byGroup = new Map();
  const byDeliveryDetail = new Map();
  const byCustomer = new Map();
  const anomalies = [];

  const add = (map, key, qty, rp) => {
    let cur = map.get(key);
    if (!cur) { cur = { trx: 0, qty: 0, rp: 0 }; map.set(key, cur); }
    cur.trx += 1; cur.qty += qty; cur.rp += rp;
  };

  for (const [sheetName, rows] of Object.entries(sheetsData)) {
    if (!Array.isArray(rows) || rows.length < 2) continue;
    const hdr = rows[0].map((h) => String(h || "").trim().toLowerCase());
    const idx = (re, fb) => { const i = hdr.findIndex((h) => re.test(h)); return i >= 0 ? i : fb; };
    const iNo = idx(/^no\b/, 0);
    const iCust = idx(/customer|pelanggan|nama/, 2);
    const iTipe = idx(/tipe|jenis/, 3);
    const iQty = idx(/qty|ctn/, 4);
    const iRp = idx(/rupiah|biaya|ongkos|total/, 5);
    const iPic = idx(/pic|armada|nopol|plat/, 7);

    let mTrx = 0, mQty = 0, mRp = 0;
    for (let r = 1; r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      const no = row[iNo];
      const noNum = typeof no === "number" ? no : (/^\d+$/.test(String(no || "").trim()) ? Number(no) : NaN);
      const picRaw = String(row[iPic] || "").trim();
      const tipeRaw = String(row[iTipe] || "").trim();
      const custRaw = String(row[iCust] || "").trim();
      const qtyRaw = row[iQty];
      const rpRaw = row[iRp];
      const qty = qtyRaw === "" || qtyRaw === null || qtyRaw === undefined ? NaN : numVal(qtyRaw);
      const rp = rpRaw === "" || rpRaw === null || rpRaw === undefined ? NaN : numVal(rpRaw);
      if (!Number.isFinite(noNum)) continue;
      if (!picRaw && !tipeRaw && !custRaw && !Number.isFinite(qty) && !Number.isFinite(rp)) {
        anomalies.push({ sheet: sheetName, row: r + 1, customer: "", qty: qtyRaw, rp: rpRaw, reason: "Baris kosong / #DIV/0!" });
        continue;
      }
      if (!Number.isFinite(qty) || !Number.isFinite(rp) || qty <= 0) {
        anomalies.push({ sheet: sheetName, row: r + 1, customer: custRaw, qty: qtyRaw, rp: rpRaw, reason: "Qty kosong/<=0 atau #DIV/0!" });
      }
      const q = Number.isFinite(qty) ? qty : 0;
      const p = Number.isFinite(rp) ? rp : 0;
      mTrx += 1; mQty += q; mRp += p;

      const armada = normArmada(picRaw) || "(Kosong)";
      add(byArmada, armada, q, p);
      if (!byArmadaMonth.has(armada)) byArmadaMonth.set(armada, new Map());
      add(byArmadaMonth.get(armada), sheetName, q, p);

      const { group, detail } = classifyDelivery(tipeRaw);
      add(byGroup, group, q, p);
      add(byDeliveryDetail, group === "Via Ekspedisi" ? `Ekspedisi: ${detail}` : detail, q, p);

      const cust = String(row[iCust] || "").trim().replace(/\s+/g, " ") || "(Kosong)";
      add(byCustomer, cust, q, p);

      if (q > 0 && p / q > 800) {
        anomalies.push({ sheet: sheetName, row: r + 1, customer: cust, qty: q, rp: p, perCtn: Math.round(p / q), reason: "Outlier biaya/ctn > 800" });
      }
    }
    monthly.push({
      sheet: sheetName, trx: mTrx, qty: mQty, rp: mRp,
      rpPerCtn: mQty ? +(mRp / mQty).toFixed(2) : 0,
      rpPerTrx: mTrx ? Math.round(mRp / mTrx) : 0,
    });
  }

  const mapRows = (m) => Array.from(m.entries())
    .map(([key, v]) => ({ key, ...v, rpPerCtn: v.qty ? +(v.rp / v.qty).toFixed(2) : 0, rpPerTrx: v.trx ? Math.round(v.rp / v.trx) : 0 }))
    .sort((a, b) => b.rp - a.rp);

  const armadaMonthly = {};
  for (const [armada, mMap] of byArmadaMonth.entries()) {
    armadaMonthly[armada] = monthly.map((m) => {
      const v = mMap.get(m.sheet) || { trx: 0, qty: 0, rp: 0 };
      return { sheet: m.sheet, trx: v.trx, qty: v.qty, rp: v.rp, rpPerCtn: v.qty ? +(v.rp / v.qty).toFixed(2) : 0 };
    });
  }

  const totalTrx = monthly.reduce((a, b) => a + b.trx, 0);
  const totalQty = monthly.reduce((a, b) => a + b.qty, 0);
  const totalRp = monthly.reduce((a, b) => a + b.rp, 0);

  return {
    summary: { sheets: monthly.length, totalTrx, totalQty, totalRp, avgRpPerCtn: totalQty ? +(totalRp / totalQty).toFixed(2) : 0, avgRpPerTrx: totalTrx ? Math.round(totalRp / totalTrx) : 0 },
    monthly,
    byArmada: mapRows(byArmada),
    armadaMonthly,
    byDeliveryGroup: mapRows(byGroup),
    topDeliveryDetails: mapRows(byDeliveryDetail).slice(0, 15),
    topCustomers: mapRows(byCustomer).slice(0, 15),
    anomalies: anomalies.slice(0, 25),
    anomalyCount: anomalies.length,
  };
}

async function executeTool(name, args) {
  switch (name) {
    case "list_sheets":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const used = sheets.items.map((s) => {
          const r = s.getUsedRangeOrNullObject(true);
          r.load("isNullObject,rowCount,columnCount");
          return { name: s.name, r };
        });
        await ctx.sync();
        return used.map((u) => ({
          name: u.name,
          rows: u.r.isNullObject ? 0 : u.r.rowCount,
          cols: u.r.isNullObject ? 0 : u.r.columnCount,
        }));
      });
    case "read_workbook":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const wanted = Array.isArray(args.sheets) && args.sheets.length
          ? new Set(args.sheets.map(String))
          : null;
        const limit = args.maxRowsPerSheet > 0 ? args.maxRowsPerSheet : 200;
        const targets = sheets.items.filter((s) => !wanted || wanted.has(s.name));
        const ranges = targets.map((s) => {
          const r = s.getUsedRange(true);
          r.load("address,values,rowCount");
          return { name: s.name, r };
        });
        await ctx.sync();
        const out = {};
        for (const item of ranges) {
          out[item.name] = {
            address: item.r.address,
            totalRows: item.r.rowCount,
            truncated: item.r.rowCount > limit,
            values: item.r.values.slice(0, limit),
          };
        }
        return out;
      });
    case "aggregate_workbook":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        const wanted = Array.isArray(args.sheets) && args.sheets.length
          ? new Set(args.sheets.map(String))
          : null;
        const targets = sheets.items.filter((s) =>
          wanted ? wanted.has(s.name) : !/^(dashboard|analisa|ringkasan)/i.test(s.name)
        );
        const ranges = targets.map((s) => {
          const r = s.getUsedRange(true);
          r.load("values");
          return { name: s.name, r };
        });
        await ctx.sync();
        const map = {};
        for (const t of ranges) map[t.name] = t.r.values;
        return aggregateSheets(map);
      });
    case "summarize_table":
      return Excel.run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const r = ws.getUsedRange(true);
        r.load("values");
        await ctx.sync();
        return summarizeRows(r.values, args);
      });
    case "read_used_range":
      return Excel.run(async (ctx) => {
        const ws = sheetOf(ctx, args.sheet);
        const r = ws.getUsedRange(true);
        r.load("address,values,rowCount");
        await ctx.sync();
        const limit = args.maxRows > 0 ? args.maxRows : 500;
        const values = r.values.slice(0, limit);
        return { address: r.address, totalRows: r.rowCount, truncated: r.rowCount > limit, values };
      });
    case "read_range":
      return Excel.run(async (ctx) => {
        const r = rangeOf(ctx, args);
        r.load("values");
        await ctx.sync();
        return r.values;
      });
    case "write_range":
      return Excel.run(async (ctx) => {
        const rows = args.values.length, cols = Math.max(...args.values.map((r) => r.length));
        const norm = args.values.map((row) => Array.from({ length: cols }, (_, i) => (i < row.length ? row[i] : "")));
        const r = rangeOf(ctx, args).getCell(0, 0).getResizedRange(rows - 1, cols - 1);
        r.values = norm;
        await ctx.sync();
        return "ok (" + rows + "x" + cols + ")";
      });
    case "format_range":
      return Excel.run(async (ctx) => {
        const r = rangeOf(ctx, args);
        const f = r.format;
        if (args.bold !== undefined) f.font.bold = args.bold;
        if (args.fillColor) f.fill.color = args.fillColor;
        if (args.fontColor) f.font.color = args.fontColor;
        if (args.numberFormat) {
          r.load("rowCount,columnCount");
          await ctx.sync();
          r.numberFormat = Array.from({ length: r.rowCount }, () => Array.from({ length: r.columnCount }, () => args.numberFormat));
        }
        if (args.autofit) f.autofitColumns();
        await ctx.sync();
        return "ok";
      });
    case "add_sheet":
      return Excel.run(async (ctx) => {
        const existing = ctx.workbook.worksheets.getItemOrNullObject(args.name);
        existing.load("isNullObject,charts/items/id");
        await ctx.sync();
        if (!existing.isNullObject) {
          if (args.replace) {
            for (const c of existing.charts.items) c.delete();
            existing.getUsedRange(true).clear();
            existing.activate();
            await ctx.sync();
            return args.name + " (cleared)";
          }
          throw new Error("Sheet '" + args.name + "' sudah ada.");
        }
        const ws = ctx.workbook.worksheets.add(args.name);
        ws.activate();
        await ctx.sync();
        return args.name;
      });
    case "create_chart":
      return Excel.run(async (ctx) => {
        const { sheet, range } = parse(args);
        const ws = sheetOf(ctx, sheet);
        const dataRange = ws.getRange(range);
        const type = resolveChartType(args.chartType);
        const chart = ws.charts.add(type, dataRange, Excel.ChartSeriesBy.auto);
        if (args.title) chart.title.text = args.title;
        if (args.topLeftCell) chart.setPosition(args.topLeftCell);
        if (args.width) chart.width = args.width;
        if (args.height) chart.height = args.height;
        chart.load("name");
        await ctx.sync();
        return "chart " + chart.name + " (" + type + ")";
      });
    default:
      throw new Error("Tool tidak dikenal: " + name);
  }
}
if (typeof module !== "undefined") module.exports = { parse, resolveChartType, normArmada, classifyDelivery, aggregateSheets, summarizeRows, TOOL_SCHEMAS, executeTool };
