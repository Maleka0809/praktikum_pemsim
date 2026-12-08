# Hasil Eksekusi Implementation Plan Simulasi JaamSim Soal 10.4 (Job-Shop Lima Stasiun)

**Engine:** `JaamSim2026-05` (`jaamsim-2026-05`)  
**Folder Proyek:** `Project_Simulasi_10_4/`  
**Metode Analisis:** Output langsung `.dat` dan `.rep` JaamSim 2026-05 + perhitungan rumus Dudewicz-Dalal (tanpa Python, C, maupun Excel).

---

## Fase 1: Validasi Model Induk 1 Replikasi (`Master_10_4_Baseline.cfg` & `Master_10_4_AltB.cfg`)

Konfigurasi steady-state memakai `InitializationDuration = 80 h` (warm-up 10 hari kerja) dan `RunDuration = 720 h` (pengamatan 90 hari kerja, total `800 h` per replikasi) dengan `PrintReport = TRUE`.

| Metrik Verifikasi (`.rep` & `.dat` JaamSim) | `Master_10_4_Baseline` (`[3,2,4,3,1]`) | `Master_10_4_AltB` (`[3,3,4,3,1]`) | Catatan |
| :--- | :---: | :---: | :--- |
| `TotalTime` seluruh komponen | `720.0 h` | `720.0 h` | Fase pengamatan bersih pasca warm-up `80 h` |
| `JobGen` / `Sink` (`NumberProcessed`) | `2864` / `2856` | `2937` / `2915` | Aliran entitas utuh tanpa kehilangan |
| `StatType1` (Tipe 1, bobot `0.30`) | `6.9783 h` (`n = 822`) | `4.7749 h` (`n = 879`) | Delay tipe 1 turun pasca +1 mesin WS2 |
| `StatType2` (Tipe 2, bobot `0.50`) | `6.8294 h` (`n = 1464`) | `8.5912 h` (`n = 1456`) | Variabilitas acak antarstream independen |
| `StatType3` (Tipe 3, bobot `0.20`) | `10.7130 h` (`n = 570`) | `10.3026 h` (`n = 580`) | Delay tipe 3 berkurang |
| `Q_WS2 QueueLengthAverage` (maks) | `7.1808` (`23`) | `0.8919` (`14`) | Antrean WS2 turun `87.6%` |
| `ResWS2 UnitsInUseAverage` (utilisasi) | `1.9087` (`95.4%`) | `2.0327` (`67.8%`) | Kemacetan jenuh WS2 terurai |
| **Overall Average Job Total Delay** | **`7.6508 h`** | **`7.7886 h`** | Valid, nol `NaN` (bukti 1 rep saja tidak cukup) |

---

## Fase 2: Validasi 20 Replikasi Baseline (`Soal_10_4_Baseline_20Rep.cfg`)

File model dan output: `Soal_10_4_Baseline_20Rep.cfg` & `Soal_10_4_Baseline_20Rep.dat` (`GlobalSubstreamSeed = ReplicationNumber + 51000`, `RandomSeed = 5100..5121`).

- Rata-rata overall delay (`20` replikasi): $\bar{X}_0(20) = 14.1654$ jam ($\text{HW}_{95} = 2.2181$ jam)
- Simpangan baku dan variansi sampel: $S = 4.7395$ jam, $S^2 = 22.4627$ (rentang `6.0996` hingga `24.5609` jam)

| Stasiun Kerja | Kapasitas ($m_k$) | Utilisasi Teoretis ($\rho_k$) | Utilisasi Simulasi 20 Rep (`.dat`) | Selisih Absolut | Status Beban |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **WS1** | `3` | `96.0%` | `96.44%` | `0.44%` | Kritis (kandidat Alt A) |
| **WS2** | `2` | `99.0%` | `98.20%` | `0.80%` | **Bottleneck terberat (kandidat Alt B)** |
| **WS3** | `4` | `72.5%` | `72.28%` | `0.22%` | Longgar |
| **WS4** | `3` | `97.3%` | `96.93%` | `0.37%` | Kritis (kandidat Alt C) |
| **WS5** | `1` | `80.0%` | `79.82%` | `0.18%` | Moderat |

Seluruh selisih absolut di bawah `0.80%` dan urutan kemacetan simulasi (`WS2 > WS4 > WS1`) identik dengan perhitungan analitik beban kerja.

---

## Fase 3 & Fase 4: Prosedur Seleksi Dua Tahap Dudewicz-Dalal ($k = 3$)

Konstanta dari **Tabel 10.11** (Appendix 10B Law 2015):
- $k = 3$ kandidat (`Alt A: +WS1`, `Alt B: +WS2`, `Alt C: +WS4`)
- $n_0 = 20$ replikasi Tahap 1 per alternatif
- $P^* = 0.90$, $d^* = 1.0$ jam ($(d^*)^2 = 1.0$), $h_1 = 2.342$ ($h_1^2 = 5.484964$)

### Independensi Stream Acak (Tanpa Common Random Numbers)

| Alternatif | Konfigurasi Mesin | Tahap 1 (`20` rep) | Tahap 2 ($N_i - 20$ rep) |
| :--- | :---: | :--- | :--- |
| **Alt A (+WS1)** | `[4, 2, 4, 3, 1]` | `Soal_10_4_Tahap1_AltA.cfg` (`+52000`, seed `5200..5221`) | `Soal_10_4_Tahap2_AltA.cfg` (`65` rep, `+62000`, seed `6200..6221`) |
| **Alt B (+WS2)** | `[3, 3, 4, 3, 1]` | `Soal_10_4_Tahap1_AltB.cfg` (`+53000`, seed `5300..5321`) | `Soal_10_4_Tahap2_AltB.cfg` (`97` rep, `+63000`, seed `6300..6321`) |
| **Alt C (+WS4)** | `[3, 2, 4, 4, 1]` | `Soal_10_4_Tahap1_AltC.cfg` (`+54000`, seed `5400..5421`) | `Soal_10_4_Tahap2_AltC.cfg` (`37` rep, `+64000`, seed `6400..6421`) |

### Rekapitulasi Perhitungan Tahap 1, Tahap 2, Bobot, dan Estimator $\tilde{X}_i$

| Alternatif | $\bar{X}_i^{(1)}(20)$ | $S_i^2(20)$ | Total $N_i$ | Tambahan ($N_i - 20$) | $\bar{X}_i^{(2)}$ | $W_{i1}$ | $W_{i2}$ | $\tilde{X}_i(N_i)$ (jam) | Peringkat |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Alt A (+WS1)** | `11.1647` | `15.3949` | `85` | `65` | `10.1915` | `0.2698` | `0.7302` | **`10.4541`** | 3 |
| **Alt B (+WS2)** | `8.6935` | `21.1608` | `117` | `97` | `8.6550` | `0.2047` | `0.7953` | **`8.6629`** | **1 (Terbaik)** |
| **Alt C (+WS4)** | `8.6307` | `10.2916` | `57` | `37` | `8.8650` | `0.3980` | `0.6020` | **`8.7717`** | 2 |

### Keputusan Akhir

- Sistem dengan estimator terbobot terkecil adalah **Alt B (+1 mesin WS2, `[3, 3, 4, 3, 1]`)** dengan $\tilde{X}_2 = 8.6629$ jam (turun `38.8%` dari baseline `14.1654` jam).
- Hasil total `259` replikasi independen (`85 + 117 + 57`) ini membalikkan peringkat Tahap 1 (`Alt C = 8.6307` jam vs `Alt B = 8.6935` jam) sekaligus membalikkan temuan tentatif 1 replikasi Law *Section 2.7.3* (`Alt C = 7.5` jam vs `Alt B = 7.6` jam).
- Selisih Alt B terhadap peringkat kedua Alt C (`8.7717` jam) sebesar `0.1088` jam berada di dalam zona indiferensi $d^* = 1.0$ jam karena WS2 (`99.0%`) dan WS4 (`97.3%`) sama-sama jenuh di atas `97%`. Sesuai prosedur Dudewicz-Dalal ($P^* = 0.90, d^* = 1.0$ jam), **Alt B (+1 mesin WS2)** ditetapkan sebagai prioritas investasi pertama, diikuti **Alt C (+1 mesin WS4)** sebagai prioritas tahap berikutnya.

---

## Checklist Verifikasi (Semua Terpenuhi)

- [x] `Master_10_4_Baseline.cfg` dan `Master_10_4_AltB.cfg` lolos uji 1 replikasi (`TotalTime = 720.0 h`, nol `NaN`, `.rep` lengkap).
- [x] `Soal_10_4_Baseline_20Rep.cfg` tervalidasi terhadap utilisasi teoretis lima stasiun (selisih absolut `< 0.80%`).
- [x] Tahap 1 (`Soal_10_4_Tahap1_Alt{A,B,C}.cfg`, $n_0 = 20$) dan Tahap 2 (`Soal_10_4_Tahap2_Alt{A,B,C}.cfg`, `65 / 97 / 37` rep) memakai file `.cfg`, `GlobalSubstreamSeed`, dan `RandomSeed` independen baru (`+51000..+64000`).
- [x] Seluruh `.dat` di `Project_Simulasi_10_4/` dibangkitkan langsung oleh `jaamsim-2026-05 -h` dan terverifikasi lewat `./demo_10_4.sh dd`.
