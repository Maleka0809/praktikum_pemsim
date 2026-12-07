# Project Kelompok Pemodelan dan Simulasi — Soal 10.2 & Soal 10.4

**Acuan:** Averill M. Law, *Simulation Modeling and Analysis* (5th Ed., hlm. 603–604)  
**Tools:** JaamSim 2026-05, Microsoft Excel, dan LaTeX (`pdflatex`)

## Struktur Utama (`SIMULATION_PROJECT/`)
- **`SIMULATION_PROJECT/SOAL_10_2/`**
  - `MODEL/` — Model JaamSim Zippytel ($M/M/1$) & Klunkytel ($M/M/2$), termasuk versi 1-replikasi (`Preview_1Rep_*.cfg`) untuk demo GUI bebas `NaN`.
  - `OUTPUT/` — Output mentah JaamSim (`.dat` & `.rep`) untuk Bagian (a) Paired-$t$, Bagian (b) Welch-$t$, dan Bagian (c) Prosedur Dudewicz–Dalal ($\mathcal{DD}$).
  - `EXCEL/` — `Analysis_Paired_t.xlsx`, `Analysis_Welch_t.xlsx`, dan `Analysis_DD_10_2.xlsx` (seluruh formula aktif, 0 galat).
  - `REPORT/` — `Report_10_2.tex` & `Report_10_2.pdf` (laporan LaTeX terpisah Soal 10.2).
- **`SIMULATION_PROJECT/SOAL_10_4/`**
  - `MODEL/` — Model Job-Shop 5 Stasiun Kerja (`Baseline.cfg`, `AltA_WS1.cfg`, `AltB_WS2.cfg`, `AltC_WS4.cfg`, dan `Preview_1Rep_*.cfg`).
  - `OUTPUT/` — Output mentah JaamSim (`.dat` & `.rep`) untuk validasi baseline (20 rep) dan 3 alternatif Prosedur $\mathcal{DD}$ (Tahap 1 & Tahap 2).
  - `EXCEL/` — `Analysis_DD_10_4.xlsx` (formula aktif, 0 galat).
  - `REPORT/` — `Report_10_4.tex` & `Report_10_4.pdf` (laporan LaTeX terpisah Soal 10.4).
- **`SIMULATION_PROJECT/FINAL_REPORT/`**
  - `Combined_Report.tex` & `Combined_Report.pdf` — Laporan gabungan lengkap (40 halaman total, 28 halaman isi utama BAB I–VII) mencakup *Business Process*, *Input Analysis*, Model Simulasi, *Tools*, *Output Analysis*, dan Rekomendasi *Decision Policy*.

## Ringkasan Hasil
- **Soal 10.2:** Paired-$t$ 90% CI = `[-1,2717; 4,4207]` mnt; Welch-$t$ 90% CI ($df=9$) = `[-3,3465; 2,6142]` mnt; Prosedur $\mathcal{DD}$ memilih **Klunkytel** ($\tilde{X} = 3{,}7411$ mnt vs Zippytel $3{,}9732$ mnt; catatan: selisih $0{,}2321 < d^* = 0{,}40$ mnt berada di dalam *indifference zone*).
- **Soal 10.4:** Validasi Baseline `[3,2,4,3,1]` (20 rep) = `12,4718` jam; Prosedur $\mathcal{DD}$ merekomendasikan **Alt B: Tambah 1 Mesin di WS2 (`[3,3,4,3,1]`)** dengan $\tilde{X} = 8{,}0321$ jam ($N_2 = 23$, turun $35{,}6\%$ dari baseline, unggul $1{,}30$ jam $> d^* = 1{,}0$ jam dari Alt C +WS4 $9{,}3348$ jam dan Alt A +WS1 $10{,}3555$ jam).
