const TOOL_SCHEMAS = [
  { type: "function", function: { name: "list_sheets", description: "Daftar nama semua worksheet di workbook aktif.", parameters: { type: "object", properties: {}, additionalProperties: false } } },
  { type: "function", function: { name: "read_used_range", description: "Baca seluruh isi sel terpakai (getUsedRange) dari satu worksheet sekaligus, lebih cepat/akurat untuk sheet besar.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Nama worksheet persis seperti dari list_sheets (opsional; default sheet aktif)." }, maxRows: { type: "integer", description: "Batas baris maksimal (default 500)." } }, additionalProperties: false } } },
  { type: "function", function: { name: "read_range", description: "Baca nilai sebuah range A1. Kirim nama sheet di parameter 'sheet' dan range tanpa nama sheet, mis. sheet='Januari 2026', range='A1:H40'.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Nama worksheet persis seperti dari list_sheets (opsional; default sheet aktif)." }, range: { type: "string", description: "Range A1 tanpa nama sheet, mis. 'A1:H40'." } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "write_range", description: "Tulis array 2D nilai atau formula (=SUM(...), =SUMIF(...)) ke range mulai dari sel kiri-atas. Range boleh satu sel; array di-resize otomatis.", parameters: { type: "object", properties: { sheet: { type: "string" }, range: { type: "string", description: "Range A1 tanpa nama sheet, mis. 'A1'." }, values: { type: "array", items: { type: "array", items: {} } } }, required: ["range", "values"], additionalProperties: false } } },
  { type: "function", function: { name: "format_range", description: "Format range: bold, numberFormat (mis. '#,##0' atau 'yyyy-mm-dd'), fillColor & fontColor hex, autofit kolom.", parameters: { type: "object", properties: { sheet: { type: "string" }, range: { type: "string" }, bold: { type: "boolean" }, numberFormat: { type: "string" }, fillColor: { type: "string" }, fontColor: { type: "string" }, autofit: { type: "boolean" } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "add_sheet", description: "Tambah worksheet baru (atau aktifkan/pakai ulang bila sudah ada jika replace=true).", parameters: { type: "object", properties: { name: { type: "string" }, replace: { type: "boolean", description: "Jika true dan sheet sudah ada, hapus isinya daripada error." } }, required: ["name"], additionalProperties: false } } },
  { type: "function", function: { name: "create_chart", description: "Buat diagram/chart Excel dari range tabel (kolom pertama label, kolom lain seri angka). Jenis: ColumnClustered, Line, LineMarkers, Pie, BarClustered, Area.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Sheet tujuan tempat data & chart berada." }, range: { type: "string", description: "Range data tabel termasuk header, mis. 'A1:C13'." }, chartType: { type: "string", description: "ColumnClustered | Line | LineMarkers | Pie | BarClustered | Area" }, title: { type: "string" }, topLeftCell: { type: "string", description: "Posisi sel kiri-atas chart, mis. 'F2'." }, width: { type: "number" }, height: { type: "number" } }, required: ["range", "chartType"], additionalProperties: false } } },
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

async function executeTool(name, args) {
  switch (name) {
    case "list_sheets":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        return sheets.items.map((s) => s.name);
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
        existing.load("isNullObject");
        await ctx.sync();
        if (!existing.isNullObject) {
          if (args.replace) {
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
if (typeof module !== "undefined") module.exports = { parse, resolveChartType, TOOL_SCHEMAS, executeTool };
