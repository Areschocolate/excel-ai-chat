const TOOL_SCHEMAS = [
  { type: "function", function: { name: "list_sheets", description: "Daftar nama worksheet di workbook aktif.", parameters: { type: "object", properties: {}, additionalProperties: false } } },
  { type: "function", function: { name: "read_range", description: "Baca nilai sebuah range A1. Contoh: 'Sheet1!A1:C10' atau 'A1:C10' (sheet aktif).", parameters: { type: "object", properties: { range: { type: "string" } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "write_range", description: "Tulis array 2D nilai ke range, mulai dari sel kiri-atas. Range boleh satu sel; array di-resize otomatis.", parameters: { type: "object", properties: { range: { type: "string" }, values: { type: "array", items: { type: "array", items: {} } } }, required: ["range", "values"], additionalProperties: false } } },
  { type: "function", function: { name: "format_range", description: "Format range: bold, numberFormat (mis. '#,##0' atau 'yyyy-mm-dd'), fillColor & fontColor hex.", parameters: { type: "object", properties: { range: { type: "string" }, bold: { type: "boolean" }, numberFormat: { type: "string" }, fillColor: { type: "string" }, fontColor: { type: "string" } }, required: ["range"], additionalProperties: false } } },
  { type: "function", function: { name: "add_sheet", description: "Tambah worksheet baru dengan nama tertentu.", parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"], additionalProperties: false } } },
];

async function executeTool(name, args) {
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
        const r = ctx.workbook.getRange(args.range);
        r.load("values");
        await ctx.sync();
        return r.values;
      });
    case "write_range":
      return Excel.run(async (ctx) => {
        const rows = args.values.length, cols = Math.max(...args.values.map((r) => r.length));
        const r = ctx.workbook.getRange(args.range).getCell(0, 0).getResizedRange(rows - 1, cols - 1);
        r.values = args.values;
        await ctx.sync();
        return "ok";
      });
    case "format_range":
      return Excel.run(async (ctx) => {
        const f = ctx.workbook.getRange(args.range).format;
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
