---
title: Arsitektur dan Pipeline Repositori praktikum_pemsim
aliases:
  - Arsitektur Repo
  - Pipeline Simulasi
tags:
  - architecture
  - pipeline
  - jaamsim
  - excel
  - latex
category: architecture
case: all
tool: JaamSim 2026-05 + Python + Excel + LaTeX
status: verified
source_ref: build_sim_project_jaamsim.py
---

# Arsitektur dan Pipeline Repositori `praktikum_pemsim`

Kembali ke [[00 Atlas]] | Lihat visualisasi di [[Peta Proyek.canvas]].

> [!info] Status Git & Provenance
> - **Branch & Commit:** `f280b31` (`HEAD -> main, origin/main`) — *Add complete JaamSim, Excel, and LaTeX simulation project for Law 10.2 & 10.4* (93 file, 41.984 baris tambahan).
> - **Tim Penyusun (pada `Combined_Report.tex`):** Maleka Ghaniya (`5025241189`), Denzel Daniels (`502524228`), dan slot Anggota 3 pada halaman judul.

## 1. Dua Generasi Artefak dalam Satu Repositori

Repositori ini menyimpan dua lapisan artefak yang saling berkaitan:

1. **Lapisan Root (Prototipe Awal SimPy $\to$ Migrasi JaamSim Terkonsolidasi):**
   - [simulasi_law_10_2_dan_10_4.py](../simulasi_law_10_2_dan_10_4.py) & [simulasi_output.txt](../simulasi_output.txt): Implementasi DES awal berbasis Python `simpy` + `random.Random` + `scipy.stats` (belum memakai JaamSim).
   - [jalankan_jaamsim.py](../jalankan_jaamsim.py): Menggantikan mesin simulasi menjadi `JaamSim2026-05.exe -h`, menghasilkan model di `jaamsim_models/*.cfg`, dan menulis [hasil_simulasi.json](../hasil_simulasi.json) (yang hasilnya identik untuk metrik inti dengan `SIMULATION_PROJECT/verified_results.json`, waktu eksekusi `53.3` detik).
   - [buat_excel.py](../buat_excel.py) $\to$ [Perhitungan_Simulasi_Law_10_2_dan_10_4.xlsx](../Perhitungan_Simulasi_Law_10_2_dan_10_4.xlsx): Workbook tunggal 4 sheet (`Ringkasan`, `Soal_10.2_ab`, `Soal_10.2_c_DD`, `Soal_10.4_JobShop_DD`).
   - [buat_screenshot_dan_grafik.py](../buat_screenshot_dan_grafik.py), [ambil_screenshot_jaamsim.py](../ambil_screenshot_jaamsim.py), [buat_visual_jaamsim.py](../buat_visual_jaamsim.py), dan [Laporan_Simulasi_Law_10_2_dan_10_4.tex](../Laporan_Simulasi_Law_10_2_dan_10_4.tex) (`.pdf`): Visualisasi dan laporan versi ringkas.
2. **Lapisan `SIMULATION_PROJECT/` (Struktur Final Terpisah Sesuai Implementation Plan):**
   - Dibangun secara terprogram oleh 4 skrip `build_sim_project_*.py` dengan pemisahan penuh antara `SOAL_10_2/`, `SOAL_10_4/`, dan `FINAL_REPORT/`.

```mermaid
flowchart TD
    J[jalankan_jaamsim.py<br/>Generator .cfg & parser .dat] --> B1[build_sim_project_jaamsim.py]
    B1 -->|JaamSim2026-05.exe -h| OUT[MODEL/*.cfg, OUTPUT/*/*.dat & *.rep<br/>verified_results.json]
    OUT --> B2[build_sim_project_excels.py]
    B2 -->|openpyxl + Excel COM| XLSX[4 Workbook .xlsx<br/>+ PNG Audit Formula]
    OUT --> B3[build_sim_project_reports.py]
    XLSX --> B3
    B3 -->|python-docx + Word COM| DOCX[Report_10_2.docx / Report_10_4.docx<br/>Combined_Report.docx]
    OUT --> B4[build_sim_project_latex.py]
    XLSX --> B4
    B4 -->|pdflatex| PDF[SIMULATION_PROJECT/FINAL_REPORT/<br/>Combined_Report.tex & .pdf]
```

## 2. Anatomi Direktori `SIMULATION_PROJECT/`

### `SIMULATION_PROJECT/SOAL_10_2/`
- **`MODEL/`**:
  - Model utama: [Soal_10_2_Zippytel.cfg](../SIMULATION_PROJECT/SOAL_10_2/MODEL/Soal_10_2_Zippytel.cfg) (`NumberOfReplications = 133`) dan [Soal_10_2_Klunkytel.cfg](../SIMULATION_PROJECT/SOAL_10_2/MODEL/Soal_10_2_Klunkytel.cfg) (`NumberOfReplications = 65`).
  - Model pratinjau GUI 1-replikasi (`PrintReport = TRUE`): `Preview_1Rep_Zippytel.cfg` dan `Preview_1Rep_Klunkytel.cfg` (+ `.dat`, `.rep`).
- **`OUTPUT/`**:
  - `Part_A_Paired_t/`: `Zippytel_PartA_5Rep.dat`, `Klunkytel_PartA_5Rep.dat`
  - `Part_B_Welch_t/`: `Zippytel_PartB_5Rep.dat`, `Klunkytel_PartB_10Rep.dat`
  - `Part_C_DD/`: `*_Stage1_20Rep.dat`, `Zippytel_Stage2_113Rep.dat`, `Klunkytel_Stage2_45Rep.dat`, serta `*_Validation_1Rep.dat` & `.rep`
- **`EXCEL/`**:
  - `Analysis_Paired_t.xlsx` (sheet `Paired_t_10_2a`, 16 formula)
  - `Analysis_Welch_t.xlsx` (sheet `Welch_t_10_2b`, 20 formula)
  - `Analysis_DD_10_2.xlsx` (sheet `DD_Procedure_10_2c`, 30 formula)

### `SIMULATION_PROJECT/SOAL_10_4/`
- **`MODEL/`**:
  - [Baseline.cfg](../SIMULATION_PROJECT/SOAL_10_4/MODEL/Baseline.cfg) (`[3,2,4,3,1]`, `20` rep), [AltA_WS1.cfg](../SIMULATION_PROJECT/SOAL_10_4/MODEL/AltA_WS1.cfg) (`[4,2,4,3,1]`, `186` rep), [AltB_WS2.cfg](../SIMULATION_PROJECT/SOAL_10_4/MODEL/AltB_WS2.cfg) (`[3,3,4,3,1]`, `23` rep), [AltC_WS4.cfg](../SIMULATION_PROJECT/SOAL_10_4/MODEL/AltC_WS4.cfg) (`[3,2,4,4,1]`, `110` rep), plus `Preview_1Rep_Baseline.cfg` dan `Preview_1Rep_AltB_WS2.cfg`.
  - Catatan: Perbandingan `diff -u` antara `jaamsim_models/Soal_10_4_JobShop_Baseline.cfg` dan `SIMULATION_PROJECT/SOAL_10_4/MODEL/Baseline.cfg` menunjukkan keduanya identik kecuali tambahan dua baris GUI (`Simulation ShowLabels { TRUE }` dan `Simulation ShowEntityFlow { TRUE }`).
- **`OUTPUT/`**:
  - `Baseline/`: `Baseline_20Rep.dat`, `Baseline_Validation_1Rep.dat`/`.rep`
  - `AltA_WS1/`: `AltA_Stage1_20Rep.dat`, `AltA_Stage2_166Rep.dat`, `AltA_Validation_1Rep.dat`/`.rep`
  - `AltB_WS2/`: `AltB_Stage1_20Rep.dat`, `AltB_Stage2_3Rep.dat`, `AltB_Validation_1Rep.dat`/`.rep`
  - `AltC_WS4/`: `AltC_Stage1_20Rep.dat`, `AltC_Stage2_90Rep.dat`, `AltC_Validation_1Rep.dat`/`.rep`
- **`EXCEL/`**:
  - `Analysis_DD_10_4.xlsx` (sheet `DD_JobShop_10_4`, 39 formula aktif).

### `SIMULATION_PROJECT/FINAL_REPORT/`
- [Combined_Report.tex](../SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.tex) (877 baris) & [Combined_Report.pdf](../SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.pdf) (BAB I–VII + Daftar Pustaka + Lampiran A–C).
- `figures/`: 11 gambar (`grafik_soal_10_2.png`, `grafik_soal_10_4.png`, screenshot GUI/CMD JaamSim, dan tangkapan layar sheet & formula Excel).

## 3. Desain Kontrol Kualitas & Reproduksibilitas

1. **Independensi Seed Antar-Eksperimen:** Setiap eksperimen dan tahap di `build_sim_project_jaamsim.py` menggunakan kombinasi `(RandomSeed, GlobalSubstreamSeed)` yang saling lepas sehingga tidak ada tumpang tindih substream antara Tahap 1, Tahap 2, Paired-$t$, dan Welch-$t$.
2. **Validasi 0 `NaN` & Urutan `.cfg`:** Blok `Simulation RunOutputList` ditempatkan di akhir berkas `.cfg` agar seluruh `TimeUnit` terdefinisi sebelum ekspresi dievaluasi; `run_cfg_and_parse()` menolak setiap baris dengan `NaN`/`Inf`.
3. **Audit Formula Excel:** `build_sim_project_excels.py` mengeksekusi `CalculateFullRebuild` lewat `win32com.client` (Excel COM) untuk memverifikasi 0 galat formula sebelum merender PNG laporan.

> [!warning] Catatan Lingkungan Eksekusi
> Skrip `build_sim_project_jaamsim.py`, `build_sim_project_excels.py`, dan `build_sim_project_reports.py` menargetkan lingkungan **Windows** (`JaamSim2026-05.exe` pada path lokal Windows dan `win32com.client` untuk Excel/Word COM). Di Linux, seluruh artefak hasil (`.dat`, `.rep`, `.xlsx`, `.tex`, `.pdf`, `verified_results.json`) sudah tersedia siap baca dan dapat diaudit langsung tanpa eksekusi ulang.
