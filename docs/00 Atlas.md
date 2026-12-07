---
title: Atlas Dokumentasi Proyek Pemodelan dan Simulasi (Law 10.2 & 10.4)
aliases:
  - Atlas
  - Home
tags:
  - index
  - atlas
  - pemsim
  - jaamsim
  - law-2015
category: index
case: all
tool: Obsidian + Graphify
status: verified
source_ref: SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.tex
---

# Atlas Proyek Simulasi — Soal 10.2 & Soal 10.4 (Law, 5th Ed.)

> [!abstract] Ringkasan Eksekutif Repositori
> Repositori `praktikum_pemsim` berisi implementasi lengkap proyek kelompok Pemodelan dan Simulasi (Kelas E, ITS, 2026) untuk **Soal 10.2** (*Zippytel $M/M/1$ vs Klunkytel $M/M/2$*, *Example 10.1*) dan **Soal 10.4** (*Job-Shop 5 Stasiun Kerja*, *Section 2.7*) dari Averill M. Law (*Simulation Modeling and Analysis*, 5th Ed., hlm. 603–604). Eksekusi autentik dijalankan di **JaamSim 2026-05** (`0` nilai `NaN`), dianalisis lewat 4 workbook **Microsoft Excel** berformula aktif (`0` galat formula), dan dirangkum dalam laporan gabungan **LaTeX** (`Combined_Report.tex` / `Combined_Report.pdf`).

## Peta Catatan Dokumentasi (`docs/`)

| Catatan | Cakupan Utama | Tautan |
| :--- | :--- | :--- |
| **01 — Arsitektur & Pipeline** | Evolusi skrip root $\to$ `SIMULATION_PROJECT/`, struktur `.cfg`/`.dat`/`.rep`/`.xlsx`/`.tex`, skema seed | [[01 Arsitektur dan Pipeline Repo]] |
| **02 — Soal 10.2 (ATM)** | Model $M/M/1$ vs $M/M/2$, validasi 1-rep, Paired-$t$, Welch-$t$, dan Dudewicz–Dalal ($\mathcal{DD}$) | [[02 Soal 10.2 - ATM Zippytel vs Klunkytel]] |
| **03 — Soal 10.4 (Job-Shop)** | Model 5 stasiun 2-Erlang, validasi baseline, $\mathcal{DD}$ 3 alternatif, dan perbandingan Sec. 2.7.3 | [[03 Soal 10.4 - Job-Shop 5 Stasiun]] |
| **04 — Perbandingan Lokal** | Audit silang hasil JaamSim kelompok vs Python DES (`Final Project/`): seed, estimator, dan temuan *steady-state* | [[04 Perbandingan dengan Analisis Lokal]] |
| **Indeks Artefak (Base)** | Database terstruktur seluruh catatan dokumentasi dan metadatanya | ![[Indeks Artefak.base]] |
| **Peta Proyek (Canvas)** | Diagram visual alur pipeline, model, dan relasi artefak | [[Peta Proyek.canvas]] |

## Integrasi Knowledge Graph (`graphify-out/`)

> [!info] Artefak Graphify
> Graf pengetahuan repositori dibangun menggunakan `/graphify` (AST Python + ekstraksi semantik dokumen/model/konfigurasi) di folder `graphify-out/`:
> - Laporan audit graf: [GRAPH_REPORT.md](../graphify-out/GRAPH_REPORT.md)
> - Visualisasi interaktif graf: [graph.html](../graphify-out/graph.html)
> - Data graf mentah (GraphRAG JSON): [graph.json](../graphify-out/graph.json)

## Ikhtisar Hasil Utama

```mermaid
flowchart LR
    A["Soal 10.2: ATM (100 Pelanggan)"] --> B["Paired-t 90% CI: [-1.2717, 4.4207] mnt"]
    A --> C["Welch-t 90% CI (df=9): [-3.3465, 2.6142] mnt"]
    A --> D["DD (h1=1.896, d*=0.40): Klunkytel 3.7411 vs Zippytel 3.9732 mnt"]
    E["Soal 10.4: Job-Shop (80h+720h)"] --> F["Baseline [3,2,4,3,1] (20 rep): 12.4718 jam"]
    E --> G["DD (h1=2.342, d*=1.0): Alt B +WS2 = 8.0321 jam (N=23)"]
    G --> H["Unggul 1.30 jam > d* dari Alt C (+WS4: 9.3348 jam)"]
```

- **Soal 10.2:** Baik Paired-$t$ ($n_1=n_2=5$) maupun Welch-$t$ ($n_1=5, n_2=10$) memuat $0$ sehingga belum memisahkan kedua sistem pada sampel kecil. Prosedur $\mathcal{DD}$ memilih **Klunkytel ($M/M/2$)** dengan $\tilde{X}_2(65) = 3{,}7411$ menit vs Zippytel $\tilde{X}_1(133) = 3{,}9732$ menit, namun selisih $0{,}2321$ menit masih berada di dalam *indifference zone* ($d^* = 0{,}40$ menit).
- **Soal 10.4:** Prosedur $\mathcal{DD}$ merekomendasikan **Alternatif B (+1 Mesin WS2, `[3,3,4,3,1]`)** dengan $\tilde{X}_2(23) = 8{,}0321$ jam (turun $35{,}6\%$ dari baseline $12{,}4718$ jam), membalikkan kesimpulan sementara 1-replikasi *Section 2.7.3* (Alt C +WS4 $7{,}5$ jam vs Alt B $7{,}6$ jam).

## Artefak Primer Repositori

- Laporan Gabungan: [Combined_Report.tex](../SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.tex) & [Combined_Report.pdf](../SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.pdf)
- Data Terverifikasi: [verified_results.json](../SIMULATION_PROJECT/verified_results.json) & [hasil_simulasi.json](../hasil_simulasi.json)
- Orkestrator Pipeline: [build_sim_project_jaamsim.py](../build_sim_project_jaamsim.py), [build_sim_project_excels.py](../build_sim_project_excels.py), [build_sim_project_reports.py](../build_sim_project_reports.py), [build_sim_project_latex.py](../build_sim_project_latex.py)
