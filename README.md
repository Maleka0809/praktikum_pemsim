# Project Kelompok Pemodelan dan Simulasi (Soal 10.2 & Soal 10.4)

**Acuan:** Averill M. Law, *Simulation Modeling and Analysis* (5th Ed., hlm. 603 sampai 604)  
**Perangkat Lunak Simulasi Utama:** JaamSim 2026-05 dan LaTeX (Prism)

> **Direktori kerja utama:** Seluruh artefak final berada di **`SIMULATION_PROJECT/`**.

## Struktur Repositori

- **`SIMULATION_PROJECT/`** *(Artefak Utama)*
  - **`SOAL_10_2/`**
    - `MODEL/`: Model JaamSim Zippytel ($M/M/1$) dan Klunkytel ($M/M/2$), termasuk versi 1-replikasi (`Preview_1Rep_*.cfg`) untuk pratinjau GUI bebas `NaN`.
    - `OUTPUT/`: Keluaran mentah JaamSim (`.dat` dan `.rep`) untuk Bagian (a) Paired-$t$, Bagian (b) Welch-$t$, dan Bagian (c) Prosedur Dudewicz-Dalal.
    - `EXCEL/`: Arsip buku kerja kalkulasi `Analysis_Paired_t.xlsx`, `Analysis_Welch_t.xlsx`, dan `Analysis_DD_10_2.xlsx`.
    - `REPORT/`: `Report_10_2.tex` dan `Report_10_2.pdf` (laporan LaTeX terpisah Soal 10.2).
  - **`SOAL_10_4/`**
    - `MODEL/`: Model Job-Shop 5 Stasiun Kerja (`Baseline.cfg`, `AltA_WS1.cfg`, `AltB_WS2.cfg`, `AltC_WS4.cfg`, dan `Preview_1Rep_*.cfg`).
    - `OUTPUT/`: Keluaran mentah JaamSim (`.dat` dan `.rep`) untuk validasi baseline (20 replikasi) dan 3 alternatif Prosedur Dudewicz-Dalal (Tahap 1 dan Tahap 2).
    - `EXCEL/`: Arsip buku kerja kalkulasi `Analysis_DD_10_4.xlsx`.
    - `REPORT/`: `Report_10_4.tex` dan `Report_10_4.pdf` (laporan LaTeX terpisah Soal 10.4).
  - **`FINAL_REPORT/`**
    - `Laporan_Soal_10_4_ITS.tex` dan `Laporan_Soal_10_4_ITS.pdf`: Laporan format standar ITS berbasis LaTeX (24 halaman, disusun dan dikompilasi di Prism) dengan fokus khusus **Soal 10.4** menggunakan JaamSim 2026-05 (Farikh Muhammad Fauzan 5025241135 dan Denzel Daniels 5025241228).
    - `archive/`: Arsip laporan LaTeX gabungan versi awal (`Combined_Report.tex` dan `Combined_Report.pdf`).
    - `figures/`: Tangkapan layar GUI JaamSim, grafik hasil, dan logo resmi ITS (`its-logo.png`).
  - `verified_results.json`: Ringkasan hasil simulasi JaamSim (`0` nilai `NaN`).
- **`scripts/`**: Skrip pembantu otomasi proyek (`build_sim_project_jaamsim.py`, `build_sim_project_excels.py`, `build_sim_project_latex.py`, `build_sim_project_reports.py`, `build_separate_latex_reports.py`, `jalankan_jaamsim.py`).
- **`docs/` dan `graphify-out/`**: Dokumentasi Obsidian Markdown/Bases/Canvas dan graf pengetahuan repositori (`docs/00 Atlas.md`).
- **`archive/`**: Berkas prototipe generasi awal sebelum restrukturisasi ke `SIMULATION_PROJECT/`.

## Ringkasan Hasil
- **Soal 10.2 (Bagian Maleka Ghaniya, 5025241189):** Paired-$t$ 90% CI = `[-1,2717; 4,4207]` menit; Welch-$t$ 90% CI (`df=9`) = `[-3,3465; 2,6142]` menit; Prosedur Dudewicz-Dalal memilih **Klunkytel** ($\tilde{X} = 3{,}7411$ menit vs Zippytel $3{,}9732$ menit; selisih $0{,}2321 < d^* = 0{,}40$ menit berada di dalam *indifference zone*).
- **Soal 10.4 (Bagian Farikh Muhammad Fauzan, 5025241135 & Denzel Daniels, 5025241228):** Validasi Baseline `[3,2,4,3,1]` (20 replikasi) = `12,4718` jam; Prosedur Dudewicz-Dalal merekomendasikan **Alt B: Tambah 1 Mesin di WS2 (`[3,3,4,3,1]`)** dengan $\tilde{X} = 8{,}0321$ jam ($N_2 = 23$, turun $35{,}6\%$ dari baseline, unggul $1{,}3027$ jam $> d^* = 1{,}0$ jam dari Alt C +WS4 $9{,}3348$ jam dan Alt A +WS1 $10{,}3555$ jam).

