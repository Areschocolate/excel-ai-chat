const $ = (id) => document.getElementById(id);
const SYSTEM_PROMPT = [
  "Kamu asisten analis Excel. Jawab ringkas dalam bahasa Indonesia.",
  "Gunakan read_used_range (lebih akurat daripada menebak batas baris) untuk membaca setiap worksheet yang diminta; baca sekaligus jika multi-sheet.",
  "Jangan pernah menebak angka — hitung semua total/tren/persentase dari data yang sudah dibaca; gunakan formula Excel (=SUM, =AVERAGE, dst.) jika cocok.",
  "Untuk membuat hasil analisa rapi: buat sheet dashboard baru (add_sheet dengan replace=true), tulis tabel ringkasan dengan write_range, rapikan header bold + autofit + format angka (#,##0), lalu buat diagram dengan create_chart.",
  "Setelah selesai, jelaskan singkat temuan utama dan perubahan di workbook."
].join(" ");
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
    headers: {
      "Content-Type": "application/json",
      "Accept": "application/json",
      ...(c.apiKey ? { Authorization: `Bearer ${c.apiKey}` } : {}),
    },
    body: JSON.stringify({
      model: c.model,
      stream: false,
      messages,
      tools: TOOL_SCHEMAS,
      tool_choice: "auto",
    }),
  });
  const text = await res.text();
  if (!res.ok) {
    let errMsg = text.slice(0, 200);
    try {
      const d = JSON.parse(text);
      errMsg = typeof d.error === "string" ? d.error : (d.error && d.error.message) || errMsg;
    } catch {}
    throw new Error(res.status === 401 ? "API key kosong/salah — isi di Pengaturan API lalu kirim ulang. (" + errMsg + ")" : (errMsg || ("HTTP " + res.status)));
  }
  return parseChatResponse(text);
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
