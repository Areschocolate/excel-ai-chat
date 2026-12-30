const $ = (id) => document.getElementById(id);
const SYSTEM_PROMPT = "Kamu asisten Excel. Jawab singkat dalam bahasa Indonesia. Gunakan tools untuk membaca/menulis workbook; selalu pakai notasi A1. Kirim nama worksheet di parameter 'sheet' dan range tanpa nama sheet (mis. sheet='MASTER FORMULA', range='A1:H40'); panggil list_sheets dulu bila belum tahu nama sheet. Cukup satu kali read_range per sheet; jangan mengulang atau memperbesar range yang sudah terbaca. Setelah data terbaca, langsung tulis hasil lalu jawab. Tulis header tabel bold. Setelah selesai, jelaskan singkat apa yang diubah.";
let history = [{ role: "system", content: SYSTEM_PROMPT }];

function cfg() {
  return {
    baseUrl: localStorage.baseUrl || "https://rikz3zg.abc-tunnel.us/v1",
    apiKey: localStorage.apiKey || "",
    model: localStorage.model || "opencode",
  };
}

function render(role, text) {
  const d = document.createElement("div");
  d.className = "msg " + role;
  d.textContent = text;
  $("log").appendChild(d);
  $("log").scrollTop = $("log").scrollHeight;
}

async function callModel(messages) {
  const c = cfg();
  if (!c.baseUrl || !c.model) throw new Error("Isi Base URL dan Model di Pengaturan API.");
  const res = await fetch(c.baseUrl.replace(/\/+$/, "") + "/chat/completions", {
    method: "POST",
    headers: { "Content-Type": "application/json", ...(c.apiKey ? { Authorization: `Bearer ${c.apiKey}` } : {}) },
    body: JSON.stringify({ model: c.model, messages, tools: TOOL_SCHEMAS, tool_choice: "auto" }),
  });
  const data = await res.json().catch(() => ({}));
  const errMsg = typeof data.error === "string" ? data.error : data.error && data.error.message;
  if (!res.ok) throw new Error(res.status === 401 ? "API key kosong/salah — isi di Pengaturan API lalu kirim ulang. (" + (errMsg || res.status) + ")" : (errMsg || ("HTTP " + res.status)));
  if (!data.choices || !data.choices[0]) throw new Error("Respons API tidak berisi choices");
  return data.choices[0].message;
}

Office.onReady(() => {
  const c = cfg();
  $("baseUrl").value = c.baseUrl;
  $("apiKey").value = c.apiKey;
  $("model").value = c.model;
  $("save").onclick = () => {
    localStorage.baseUrl = $("baseUrl").value.trim();
    localStorage.apiKey = $("apiKey").value.trim();
    localStorage.model = $("model").value.trim();
    render("tool", "Pengaturan disimpan.");
  };
  for (const id of ["baseUrl", "apiKey", "model"]) {
    $(id).onchange = () => {
      localStorage[id] = $(id).value.trim();
      render("tool", "Pengaturan disimpan.");
    };
  }
  if (!c.apiKey) $("settings").open = true;
  $("form").onsubmit = async (e) => {
    e.preventDefault();
    const text = $("input").value.trim();
    if (!text) return;
    $("input").value = "";
    render("user", text);
    history.push({ role: "user", content: text });
    try {
      const out = await runAgent({
        messages: history,
        callModel,
        executeTool: async (name, args) => {
          render("tool", `🔧 ${name} ${JSON.stringify(args)}`);
          try {
            return await executeTool(name, args);
          } catch (err) {
            render("tool", `⚠ ${name} gagal: ${(err && err.message) || err}`);
            throw err;
          }
        },
      });
      render("assistant", out);
    } catch (err) {
      render("tool", "Error: " + ((err && err.message) || err));
    }
  };
});
