# Plan: Evaluasi add-in Excel siap pakai yang bisa diarahkan ke endpoint OpenAI-compatible

## Goal
Memutuskan dalam ≤45 menit apakah ada add-in Excel siap pakai (bukan buatan sendiri) yang bisa dipakai dengan endpoint 9router `https://rikz3zg.abc-tunnel.us/v1` + model `opencode`, dan kalau tidak ada yang cocok, tetap pakai add-in custom `C:\Users\abl\excel-ai-chat` yang sudah jalan.

## Current context / assumptions
- Add-in custom sudah jalan di Excel desktop mesin ini (`C:\Users\abl\excel-ai-chat`, di-host di GitHub Pages `https://areschocolate.github.io/excel-ai-chat/`, versi v6). Sideload via registry `HKCU\Software\Microsoft\Office\16.0\WEF\Developer` → `C:\Users\abl\excel-addin\manifest.xml`.
- Endpoint: `https://rikz3zg.abc-tunnel.us/v1`, API key `sk-845...789c`, model `opencode` (combo, `tools:true`). Verifikasi read-only hari ini: `POST /v1/responses` → **200** (bukan cuma `/v1/chat/completions`), `GET /v1/models` → 200.
- Excel desktop 2016+ (Office16, 64-bit) di Windows 11.
- **Jawaban singkat untuk "add-in bawaan Excel":** tidak ada. Microsoft 365 Copilot (bawaan/ribbon) tidak bisa diarahkan ke base URL OpenAI-compatible milik sendiri — modelnya dikunci Microsoft/Azure tenant + butuh lisensi Copilot + admin. Excel Labs (`LABS.GENERATIVEAI`, Microsoft Garage) sudah di-retire 2024 dan hanya OpenAI key. Jadi pilihannya hanya add-in pihak ketiga (AppSource/OSS) atau add-in custom.
- Kandidat yang realistis (hasil pencarian, belum diuji):
  - **A. GPT for Excel – Autosheet** (AppSource, komersial, ada free tier). Dukung custom OpenAI-compatible endpoint: mode *bulk* pakai `/v1/chat/completions`, mode *Agent* (bisa edit sel) butuh `/v1/responses` + endpoint HTTPS publik + konteks ≥32K — 9router kita lolos syarat `/v1/responses` 200. Butuh akun dashboard (Microsoft/Google sign-in).
  - **B. SheetClaw** (`github.com/cwtf/SheetClaw`, OSS, Office.js taskpane agent). Provider "generic OpenAI-compatible" = ganti base URL + model; ada confirm-before-write. Butuh build/sideload sendiri.
  - **C. ExcelLLMAddin** (`github.com/CrispStrobe/ExcelLLMAddin`, OSS, sudah di-host di `crispstrobe.github.io/ExcelLLMAddin/`). Fungsi sel `=LLM.PROMPT` + taskpane agent. Katalog provider tetap (OpenAI/OpenRouter/Ollama/…), dukungan "custom OpenAI-compatible base URL" belum pasti → dicek di Task 4.
  - **D. Excel Labs** — mati, tidak diuji. Dicatat sebagai "tidak tersedia".
- Semua kandidat dinilai dengan prompt uji yang sama seperti add-in custom: `kelompokan data berdasarkan keterangan masing-masing` di workbook `master SAP.xlsx` (sheet `MASTER FORMULA`, kolom `No`, `Formula (Base)`, `Nama Barang`, `KETERANGAN`).

## Architecture / proposed approach
Timeboxed bake-off: uji 3 kandidat satu per satu di Excel yang sama dengan prompt uji identik, isi tabel skor di `C:\Users\abl\excel-ai-chat\docs\addin-eval.md`, lalu putuskan pakai kandidat terbaik atau tetap add-in custom. Tidak ada perubahan kode ke add-in custom selama evaluasi; kalau kandidat menang, add-in custom dipertahankan sebagai fallback dan didokumentasikan cara copot sideload-nya.

## Step-by-step tasks

### Task 0 — Siapkan berkas uji & tabel skor (2 menit)
```bash
mkdir -p /c/Users/abl/excel-ai-chat/docs
cat > /c/Users/abl/excel-ai-chat/docs/addin-eval.md <<'EOF'
# Evaluasi add-in Excel OpenAI-compatible (2026-12-30)
Endpoint: https://rikz3zg.abc-tunnel.us/v1 | model: opencode

Kriteria (1-3): custom base URL, agent edit sel (tool calling), tanpa akun vendor, tanpa hosting sendiri, lisensi, hasil prompt uji.

| Kandidat | Custom URL | Agent edit | Tanpa akun | Tanpa hosting | Lisensi | Prompt uji | Total |
|---|---|---|---|---|---|---|---|
| A. GPT for Excel (Autosheet) | | | | | | | |
| B. SheetClaw | | | | | | | |
| C. ExcelLLMAddin | | | | | | | |
| D. Custom (v6) | 3 | 3 | 3 | 3 | MIT | jalan | 15 |

Prompt uji: "kelompokan data berdasarkan keterangan masing-masing" di master SAP.xlsx / sheet MASTER FORMULA.
EOF
cat /c/Users/abl/excel-ai-chat/docs/addin-eval.md | head -5
```
Expected: 5 baris pertama file tampil (`# Evaluasi add-in ...`).

### Task 1 — Pastikan Copilot bawaan tidak bisa diarahkan (2 menit, tanpa install)
Buka Excel → tab **Home** → cek ada tidak tombol **Copilot**. Kalau ada, klik → Settings/About: tidak ada field base URL / API key / model. Catat di `docs/addin-eval.md` baris "Copilot: tidak bisa custom endpoint". Tidak ada langkah lain — Copilot dikonfigurasi hanya lewat M365 admin center (Azure OpenAI tenant), di luar scope.

### Task 2 — Kandidat A: GPT for Excel – Autosheet (15 menit)
1. Excel → Insert → **Get Add-ins** → Store → cari `GPT for Excel` → Add.
2. Buka taskpane → Sign in (Microsoft/Google) → buka `https://dashboard.autosheet.com` → **Custom API endpoints**.
3. Tab **Bulk models** → **OpenAI-compatible endpoints (Chat Completions)**: Endpoint URL `https://rikz3zg.abc-tunnel.us/v1`, API key `sk-845...789c` → tambah model `opencode`.
4. Tab **Agent models** → **OpenAI-compatible endpoints (Responses API)**: Endpoint URL `https://rikz3zg.abc-tunnel.us/v1`, model ID `opencode`, API key sama.
5. Di Excel, panggil fungsi bulk: di sel kosong `=GPT("tes")` (atau nama fungsi sesuai UI) → harus keluar teks.
6. Buka mode Agent di taskpane, pilih model `opencode`, buka `master SAP.xlsx`, kirim prompt uji.
Expected lulus: sheet baru berisi grup per `KETERANGAN` (ACTIVE / BELUM LAUNCHING / DISCONTINUE) dan data asli tidak rusak. Kalau Agent menolak endpoint (butuh field Responses lain), catat "Agent gagal, bulk jalan" dan isi skor sebagian.

### Task 3 — Kandidat B: SheetClaw (10 menit)
```bash
cd /c/Users/abl/AppData/Local/hermes/cache/scratch
git clone --depth 1 https://github.com/cwtf/SheetClaw sheetclaw 2>&1 | tail -2
ls sheetclaw | head
```
Baca `sheetclaw/README.md` bagian install/sideload; ikuti persis (kemungkinan `npm i && npm run build` lalu sideload `manifest.xml` lewat registry `WEF\Developer` — cara sama dengan add-in custom, lihat Task 5). Lalu di Settings SheetClaw: provider **Generic OpenAI-compatible**, base URL `https://rikz3zg.abc-tunnel.us/v1`, model `opencode`, API key. Kirim prompt uji.
Expected lulus: taskpane minta konfirmasi sebelum menulis, setelah disetujui sheet grup terbentuk. Kalau build butuh >10 menit, hentikan dan beri skor 0 untuk kriteria "tanpa hosting".

### Task 4 — Kandidat C: ExcelLLMAddin (8 menit)
1. Ambil manifest: buka `https://github.com/CrispStrobe/ExcelLLMAddin` → folder `officejs/` → unduh `manifest.xml` (raw). Simpan `C:\Users\abl\excel-addin\llmaddin-manifest.xml`.
2. Sideload sementara (Id beda dari add-in custom, aman berdampingan):
```bash
MSYS2_ARG_CONV_EXCL='*' reg add 'HKCU\Software\Microsoft\Office\16.0\WEF\Developer' /v '<Id-dari-manifest>' /t REG_SZ /d 'C:\Users\abl\excel-addin\llmaddin-manifest.xml' /f
```
Expected: `The operation completed successfully.`
3. Restart Excel → Insert → My Add-ins → Developer Add-ins → add-in LLM → Settings → cari opsi **custom base URL**. Kalau ada: isi endpoint + key + `opencode`, kirim prompt uji. Kalau tidak ada: catat "tidak dukung custom endpoint", selesai.
4. Bersihkan setelah selesai: `MSYS2_ARG_CONV_EXCL='*' reg delete 'HKCU\Software\Microsoft\Office\16.0\WEF\Developer' /v '<Id-dari-manifest>' /f`.

### Task 5 — Putuskan (5 menit)
1. Jumlahkan skor di `docs/addin-eval.md`. Ambang: kandidat menang hanya kalau total ≥ skor custom (15) **dan** prompt uji lulus **dan** tanpa akun vendor/hosting sendiri.
2. Kalau kandidat menang → pakai kandidat itu di semua PC; add-in custom tetap ter-sideload sebagai fallback (Id `3f2b9a54-6c1e-4c77-9a0e-2d7f8b1c4e11`, manifest `C:\Users\abl\excel-addin\manifest.xml`). Update `scripts/install-addin.bat` agar mengarah ke kandidat.
3. Kalau tidak ada yang lolos (paling mungkin, karena agent + custom endpoint + tanpa akun = kombinasi yang tidak disediakan gratis) → tetap add-in custom v6, catat alasan tiap kandidat gagal di `docs/addin-eval.md` sebagai bukti ke tim.
```bash
cd /c/Users/abl/excel-ai-chat && git add docs/addin-eval.md && git commit -qm "docs: add-in evaluation matrix" && git log --oneline -1
```
Expected: 1 baris commit.

## Tests / validation
- Tiap kandidat diuji dengan prompt identik `kelompokan data berdasarkan keterangan masing-masing` di `master SAP.xlsx` sheet `MASTER FORMULA`; lulus = sheet grup berisi `ACTIVE` / `BELUM LAUNCHING` / `DISCONTINUE` dengan data asli tetap utuh (cek 3 baris acak).
- Kandidat yang butuh akun/hosting sendiri langsung diskor 0 pada kriteria itu.
- Tidak ada perubahan kode add-in custom; `cd /c/Users/abl/excel-ai-chat && npm test` tetap `pass 10, fail 0` sebelum & sesudah evaluasi.
- Bersihkan registry kandidat C setelah diuji (perintah di Task 4).

## Risks, tradeoffs, open questions
- **AppSource/vendor melihat data**: add-in komersial (GPT for Excel) menyimpan konfigurasi endpoint di dashboard vendor; request model tetap ke endpoint sendiri, tapi metadata (akun, model ID) ada di vendor. Cek kebijakan IT sebelum pakai di data SAP.
- **Agent mode GPT for Excel butuh `/v1/responses` yang benar-benar kompatibel** — kita hanya cek status 200; bentuk respons bisa beda (tidak ada `output`/tool schema lengkap) → Task 2 langkah 6 bisa gagal walau pre-check lolos.
- **SheetClaw & ExcelLLMAddin = OSS tanpa dukungan**; build sendiri, update manual, kualitas bervariasi. Keuntungan: kode bisa diaudit, tanpa akun.
- **Excel Labs sudah mati** (retired 2024) — jangan dipakai; kalau masih ada di store, tidak dirawat.
- **Open questions**: (1) boleh pakai add-in pihak ketiga berbayar/akun vendor untuk data produksi? (2) kalau kandidat menang, apakah add-in custom mau dihapus total dari registry atau disimpan sebagai fallback?
