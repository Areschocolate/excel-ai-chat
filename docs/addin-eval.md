# Evaluasi add-in Excel OpenAI-compatible (2026-12-30)
Endpoint: https://rikz3zg.abc-tunnel.us/v1 | model: opencode

Kriteria (0-3): custom base URL, agent edit sel (tool calling), tanpa akun vendor, tanpa hosting sendiri, lisensi, hasil prompt uji.

| Kandidat | Custom URL | Agent edit | Tanpa akun | Tanpa hosting | Lisensi | Prompt uji | Total |
|---|---|---|---|---|---|---|---|
| A. GPT for Excel (Autosheet) | 3 | 3 (butuh /v1/responses) | 0 | 3 | komersial | belum diuji (butuh login) | 9 |
| B. SheetClaw | 3 | 3 | 3 | 3 | PolyForm Noncommercial 1.0.0 (0 untuk pakai di perusahaan) | belum diuji | 12/15 |
| C. ExcelLLMAddin | 3 | 3 | 3 | 3 | AGPL-3.0 (2) | belum diuji | 14/15 |
| D. Custom (v6) | 3 | 3 | 3 | 3 | MIT | jalan | 15 |

## Bukti

### Bawaan Excel
- Microsoft 365 Copilot: tidak ada field base URL / API key / model; hanya bisa diatur lewat M365 admin (Azure OpenAI tenant) + lisensi Copilot. Tidak bisa diarahkan ke endpoint OpenAI-compatible sendiri.
- Excel Labs (`LABS.GENERATIVEAI`): retired 2024, OpenAI key saja. Tidak dipakai.

### A. GPT for Excel – Autosheet (AppSource, komersial)
- Docs: custom endpoint didukung — Bulk = `/v1/chat/completions`, Agent = `/v1/responses` + HTTPS publik + konteks ≥32K.
- Probe: `POST https://rikz3zg.abc-tunnel.us/v1/responses` → 200 (syarat Agent lolos di level status).
- Butuh akun di dashboard.autosheet.com (Microsoft/Google sign-in) → skor "tanpa akun" = 0. Tidak diuji karena butuh login.

### B. SheetClaw (github.com/cwtf/SheetClaw)
- Hosted: https://cwtf.github.io/SheetClaw/taskpane.html (200); manifest https://cwtf.github.io/SheetClaw/manifest.xml, Id `F58DEFDB-FB64-4DA7-9F25-761DAB45DE9B`.
- Kode: `src/taskpane/components/HarnessPanel.tsx` provider `generic` dengan field `baseUrl` + `model` yang bisa diedit; `SettingsPanel.tsx` juga. Agent tool layer + confirm-before-write (README).
- Lisensi: `LICENSE.md` = PolyForm Noncommercial 1.0.0 → **tidak boleh dipakai untuk pekerjaan komersial** (PT Mahaghora) tanpa lisensi komersial.
- Sideload sudah dipasang di mesin ini: `HKCU\Software\Microsoft\Office\16.0\WEF\Developer` value `F58DEFDB-...` → `C:\Users\abl\excel-addin\sheetclaw-manifest.xml`.

### C. ExcelLLMAddin (github.com/CrispStrobe/ExcelLLMAddin)
- Hosted: https://crispstrobe.github.io/ExcelLLMAddin/taskpane.html (200); manifest https://crispstrobe.github.io/ExcelLLMAddin/manifest.xml, Id `fb886658-68fe-4712-90d5-0cf1c32e4913`.
- Kode: `officejs/src/core/llm.ts` & `agent.ts` pakai `settings.baseUrl || spec.defaultBaseUrl`; taskpane live (`https://crispstrobe.github.io/ExcelLLMAddin/taskpane.html`) memuat `id="baseUrl"` (field "Base URL override"). Fungsi sel `=LLM.*` + agent tool-calling (README).
- Lisensi: AGPL-3.0 (aman untuk pemakaian internal, wajib buka kode kalau didistribusikan).
- Sideload sudah dipasang di mesin ini: value `fb886658-...` → `C:\Users\abl\excel-addin\llmaddin-manifest.xml`.

### D. Custom v6 (C:\Users\abl\excel-ai-chat)
- MIT, hosted GitHub Pages, tool calling, sudah terbukti di master SAP.xlsx (grup per KETERANGAN).

## Langkah uji manual (butuh paste API key di UI — tidak boleh diketik lewat otomasi)
1. Restart Excel (registry add-in dibaca saat start).
2. Insert → My Add-ins → Developer Add-ins → coba **SheetClaw**: Settings → provider `Generic / OpenRouter` → Base URL `https://rikz3zg.abc-tunnel.us/v1`, Model `opencode`, API key `sk-845...789c` → chat prompt uji.
3. Ulangi untuk **ExcelLLMAddin**: Settings → Base URL override `https://rikz3zg.abc-tunnel.us/v1`, provider OpenAI, model `opencode`, API key → agent prompt uji.
4. Isi kolom "Prompt uji" di tabel, update total.
5. Copot yang tidak dipakai:
   `MSYS2_ARG_CONV_EXCL='*' reg delete 'HKCU\Software\Microsoft\Office\16.0\WEF\Developer' /v '<Id>' /f`

Prompt uji: "kelompokan data berdasarkan keterangan masing-masing" di master SAP.xlsx / sheet MASTER FORMULA.
