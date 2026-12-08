# Project Kelompok Pemodelan dan Simulasi (Soal 10.2 & Soal 10.4)

**Acuan:** Averill M. Law, *Simulation Modeling and Analysis* (5th Ed., hlm. 603 sampai 604)  
**Perangkat Lunak Simulasi Utama:** JaamSim 2026-05 dan LaTeX (Prism)  
**Tim Penyusun (Kelas E):** Farikh Muhammad Fauzan (`5025241135`), Maleka Ghaniya (`5025241189`), Denzel Daniels (`5025241228`)

## Artefak Terbaru (Siap Presentasi)

- **Presentasi Canva (Soal 10.4, 18 slide):** [Buka di Canva](https://www.canva.com/d/vFeNCy37E3-PLve)
- **File PowerPoint Ekspor Canva (Soal 10.4):** `SIMULATION_PROJECT/FINAL_REPORT/Presentasi_Soal_10_4_Canva.pptx`
- **Laporan Terbaru Soal 10.4 (Format ITS, 24 halaman):** `SIMULATION_PROJECT/FINAL_REPORT/Laporan_Soal_10_4_ITS.pdf` (sumber LaTeX: `SIMULATION_PROJECT/FINAL_REPORT/Laporan_Soal_10_4_ITS.tex`)
- **Proyek Pure JaamSim Soal 10.4:** `Project_Simulasi_10_4/` (9 model `.cfg` terpisah per fase, `.dat`, `.rep`, dan `Hasil_Perhitungan_Soal_10_4.md`)
- **Proyek Pure JaamSim Soal 10.2:** `Project_Simulasi_10_2/` (7 model `.cfg` terpisah per fase, `.dat`, `.rep`, dan `Hasil_Perhitungan_Soal_10_2.md`)
- **Skrip Demo dan Verifikator Lokal (Pure Bash + `awk` + JaamSim):** `demo_10_4.sh`

## Cara Menjalankan Demo Soal 10.4

```bash
# Verifikasi semua 9 model Project_Simulasi_10_4 dan rekap Dudewicz-Dalal via awk
./demo_10_4.sh dd

# Buka GUI JaamSim secara terisolasi di /tmp (repo tetap bersih)
./demo_10_4.sh gui master-altb
```

## Struktur Repositori

- **`Project_Simulasi_10_4/`**: Paket murni JaamSim 2026-05 untuk Soal 10.4 dengan `.cfg` terpisah (`Master_10_4_Baseline.cfg`, `Master_10_4_AltB.cfg`, `Soal_10_4_Baseline_20Rep.cfg`, `Soal_10_4_Tahap1_AltA/B/C.cfg`, `Soal_10_4_Tahap2_AltA/B/C.cfg`), keluaran `.dat`/`.rep`, serta rekap `Hasil_Perhitungan_Soal_10_4.md`.
- **`Project_Simulasi_10_2/`**: Paket murni JaamSim 2026-05 untuk Soal 10.2 (`Master_10_2.cfg`, `Soal_10_2a.cfg`, `Soal_10_2b_Z/K.cfg`, `Soal_10_2c_Tahap1.cfg`, `Soal_10_2c_Tahap2_Z/K.cfg`), keluaran `.dat`/`.rep`, serta rekap `Hasil_Perhitungan_Soal_10_2.md`.
- **`SIMULATION_PROJECT/`**:
  - `FINAL_REPORT/`: Laporan final ITS `Laporan_Soal_10_4_ITS.pdf` dan `.tex`, presentasi ekspor `Presentasi_Soal_10_4_Canva.pptx`, arsip `Combined_Report`, serta `figures/`.
  - `SOAL_10_2/` dan `SOAL_10_4/`: Arsip model gabungan, output, dan laporan generasi awal.
- **`demo_10_4.sh`**: Peluncur GUI dan verifikator headless Dudewicz-Dalal tanpa Python maupun Excel.
- **`docs/` dan `graphify-out/`**: Dokumentasi Obsidian Markdown/Bases/Canvas dan graf pengetahuan repositori (`docs/00 Atlas.md`).
- **`scripts/` dan `archive/`**: Skrip pembantu historis dan arsip prototipe awal.

## Ringkasan Hasil Terbaru (Pure JaamSim 2026-05)

- **Soal 10.2 (`Project_Simulasi_10_2/`, Maleka Ghaniya `5025241189`):** Paired-$t$ 90% CI = `[-0,7558; 9,7559]` menit; Welch-$t$ 90% CI (`df = 9`) = `[1,8079; 7,8807]` menit; Prosedur Dudewicz-Dalal memilih **Klunkytel ($M/M/2$)** ($\tilde{X}_2 = 3{,}4823$ menit, $N_2 = 125$) atas Zippytel ($M/M/1$, $\tilde{X}_1 = 4{,}0403$ menit, $N_1 = 192$) dengan selisih $0{,}5580 > d^* = 0{,}40$ menit.
- **Soal 10.4 (`Project_Simulasi_10_4/`, Farikh Muhammad Fauzan `5025241135` & Denzel Daniels `5025241228`):** Validasi Baseline `[3,2,4,3,1]` (`20` rep) = `14,1654` jam ($S = 4{,}7395$ jam, utilisasi WS2 `98,20%`); Prosedur Dudewicz-Dalal (`259` replikasi independen, $h_1 = 2{,}342$, $P^* = 0{,}90$, $d^* = 1{,}0$ jam) menempatkan **Alt B (+1 Mesin WS2, `[3,3,4,3,1]`)** di peringkat pertama dengan $\tilde{X}_2 = 8{,}6629$ jam ($N_2 = 117$, turun `38,8%` dari baseline), diikuti Alt C (+WS4, `8,7717` jam, $N_3 = 57$) dan Alt A (+WS1, `10,4541` jam, $N_1 = 85$).
