const TOOL_SCHEMAS = [
  { type: "function", function: { name: "list_sheets", description: "Daftar nama worksheet di workbook aktif.", parameters: { type: "object", properties: {}, additionalProperties: false } } },
  { type: "function", function: { name: "read_range", description: "Baca nilai sebuah range A1. Kirim nama sheet di parameter 'sheet' dan range tanpa nama sheet, mis. sheet='MASTER FORMULA', range='A1:H40'.", parameters: { type: "object", properties: { sheet: { type: "string", description: "Nama worksheet persis seperti dari list_sheets (opsional; default sheet aktif)." }, range: { type: "string", description: "Range A1 tanpa nama sheet, mis. 'A1:H40'." } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "write_range", description: "Tulis array 2D nilai ke range, mulai dari sel kiri-atas. Range boleh satu sel; array di-resize otomatis.", parameters: { type: "object", properties: { sheet: { type: "string" }, range: { type: "string", description: "Range A1 tanpa nama sheet, mis. 'A1'." }, values: { type: "array", items: { type: "array", items: {} } } }, required: ["range", "values"], additionalProperties: false } } },
  { type: "function", function: { name: "format_range", description: "Format range: bold, numberFormat (mis. '#,##0' atau 'yyyy-mm-dd'), fillColor & fontColor hex.", parameters: { type: "object", properties: { sheet: { type: "string" }, range: { type: "string" }, bold: { type: "boolean" }, numberFormat: { type: "string" }, fillColor: { type: "string" }, fontColor: { type: "string" } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "add_sheet", description: "Tambah worksheet baru dengan nama tertentu.", parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"], additionalProperties: false } } },
];

// Bangun alamat A1 yang valid untuk workbook.getRange: sheet selalu di-quote, buang kutip miring/salah.
function addr(args) {
  let r = String(args.range || "").replace(/[“”‘’]/g, "'").trim();
  const bang = r.lastIndexOf("!");
  let sheet = bang >= 0 ? r.slice(0, bang).replace(/^'+|'+$/g, "").replace(/''/g, "'") : "";
  if (bang >= 0) r = r.slice(bang + 1);
  if (args.sheet) sheet = String(args.sheet).replace(/^'+|'+$/g, "");
  r = r.replace(/^'+|'+$/g, "");
  return sheet ? `'${sheet.replace(/'/g, "''")}'!${r}` : r;
}

async function executeTool(name, args) {
  const range = name === "add_sheet" || name === "list_sheets" ? null : addr(args);
  switch (name) {
    case "list_sheets":
      return Excel.run(async (ctx) => {
        const sheets = ctx.workbook.worksheets;
        sheets.load("items/name");
        await ctx.sync();
        return sheets.items.map((s) => s.name);
      });
    case "read_range":
      return Excel.run(async (ctx) => {
        const r = ctx.workbook.getRange(range);
        r.load("values");
        await ctx.sync();
        return r.values;
      });
    case "write_range":
      return Excel.run(async (ctx) => {
        const rows = args.values.length, cols = Math.max(...args.values.map((r) => r.length));
        const r = ctx.workbook.getRange(range).getCell(0, 0).getResizedRange(rows - 1, cols - 1);
        r.values = args.values;
        await ctx.sync();
        return "ok";
      });
    case "format_range":
      return Excel.run(async (ctx) => {
        const f = ctx.workbook.getRange(range).format;
        if (args.bold !== undefined) f.font.bold = args.bold;
        if (args.numberFormat) f.numberFormat = args.numberFormat;
        if (args.fillColor) f.fill.color = args.fillColor;
        if (args.fontColor) f.font.color = args.fontColor;
        await ctx.sync();
        return "ok";
      });
    case "add_sheet":
      return Excel.run(async (ctx) => {
        ctx.workbook.worksheets.add(args.name);
        await ctx.sync();
        return args.name;
      });
    default:
      throw new Error("Tool tidak dikenal: " + name);
  }
}
if (typeof module !== "undefined") module.exports = { addr, TOOL_SCHEMAS, executeTool };
