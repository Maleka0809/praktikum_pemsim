# Hasil Eksekusi Implementation Plan — Simulasi JaamSim Soal 10.2 (a, b, c)

**Engine:** `JaamSim2026-05.exe`  
**Folder Proyek:** `Project_Simulasi_10_2/`  
**Metode Analisis:** Output langsung `.dat` / `.rep` JaamSim + perhitungan kalkulator (tanpa Excel, sesuai *Implementation Plan*).

---

## Fase 1 — Validasi Model Induk (`Master_10_2.cfg`, 1 Replikasi)

- `Sink_Z	NumberProcessed	100.0	-` (tepat **100** pelanggan selesai)
- `Sink_K	NumberProcessed	100.0	-` (tepat **100** pelanggan selesai)
- Zippytel `Queue_Z.AverageQueueTime` = **`9.338093` menit** (valid, bukan `NaN`)
- Klunkytel `Queue_K.AverageQueueTime` = **`0.753300` menit** (valid, bukan `NaN`)
- `Selisih_Z.Value` = **`8.584792` menit**

---

## Fase 2 — Soal 10.2(a): Paired-$t$ ($n_1 = n_2 = 5$, $90\%$ CI)

File model & output: `Soal_10_2a.cfg` & `Soal_10_2a.dat`.

| Replikasi | Zippytel $X_{1j}$ (menit) | Klunkytel $X_{2j}$ (menit) | Selisih $Z_j = X_{1j} - X_{2j}$ (menit) |
| :---: | :---: | :---: | :---: |
| 1 | `9.338093` | `0.753300` | `+8.584792` |
| 2 | `3.609877` | `2.896315` | `+0.713562` |
| 3 | `11.466603` | `1.529592` | `+9.937012` |
| 4 | `8.953042` | `12.041531` | `-3.088489` |
| 5 | `9.719330` | `3.365892` | `+6.353439` |

- Dari baris ringkasan `Soal_10_2a.dat` kolom ke-3 (`Selisih_Z`):
  - $\bar{Z}(5) = 4.500063$ menit, $S_Z^2(5) = 30.401034$, $\text{SE}_{\bar{Z}} = 2.465808$ menit
  - $\text{HW}_{95,\text{JaamSim}} = 6.845082$ menit (JaamSim menggunakan tabel-$t$ internal 3 desimal $t_{4, 0.975}^{(\text{J})} = 2.776$; dengan $t_{4, 0.975} = 2.776445$ presisi penuh bernilai $6.846179$ menit)
- Konversi *half-width* konsisten ke 90% CI ($df = 4$, $t_{4, 0.95} = 2.131847$, $t_{4, 0.975}^{(\text{J})} = 2.776$):
  $$\text{HW}_{90} = 6.845082 \times \frac{2.131847}{2.776} = 2.131847 \times 2.465808 = 5.256724\text{ menit}$$
- **90% CI Paired-$t$ untuk $\zeta$:**
  $$\text{CI}_{90\%} = [-0.756661,\; 9.756787]\text{ menit}$$
- **Interpretasi:** Interval memuat angka 0, sehingga belum ada perbedaan signifikan secara statistik pada tingkat kepercayaan 90%.

---

## Fase 3 — Soal 10.2(b): Pendekatan Welch ($n_1 = 5$, $n_2 = 10$, $90\%$ CI)

File model & output: `Soal_10_2b_Z.cfg` (`Soal_10_2b_Z.dat`) & `Soal_10_2b_K.cfg` (`Soal_10_2b_K.dat`).

- **Zippytel ($n_1 = 5$):** $\bar{X}_1(5) = 8.617389$ menit, $\text{HW}_{95,1} = 3.674377$ menit
- **Klunkytel ($n_2 = 10$):** $\bar{X}_2(10) = 3.773092$ menit, $\text{HW}_{95,2} = 2.253376$ menit
- Estimasi variansi rata-rata (konsisten dengan tabel-$t$ internal JaamSim $t_{4,0.975}^{(\text{J})} = 2.776$ dan $t_{9,0.975}^{(\text{J})} = 2.262$, identik dengan $S_i^2/n_i$):
  $$V_1 = \left(\frac{3.674377}{2.776}\right)^2 = 1.751978, \qquad V_2 = \left(\frac{2.253376}{2.262}\right)^2 = 0.992390$$
- Derajat kebebasan Welch:
  $$\hat{f} = \frac{(1.751978 + 0.992390)^2}{\dfrac{1.751978^2}{4} + \dfrac{0.992390^2}{9}} = 8.589986 \approx 8.5900$$
- Konvensi baku Law (2015, Section 10.2.2): pembulatan ke bilangan bulat terdekat $df = \text{round}(\hat{f}) = 9$, $t_{9, 0.95} = 1.833113$:
  $$\bar{X}_1(5) - \bar{X}_2(10) = 4.844297\text{ menit}, \qquad \text{HW}_{90} = 1.833113\sqrt{1.751978 + 0.992390} = 3.036759\text{ menit}$$
  $$\text{CI}_{90\%} = [1.807538,\; 7.881056]\text{ menit}$$
- Uji ketahanan terhadap konvensi `df` desimal:
  - `df` desimal kontinu ($\hat{f} = 8.5900$, $t = 1.843125$): $\text{CI}_{90\%} = [1.790952,\; 7.897642]$ menit.
  - `df` konservatif ($\lfloor\hat{f}\rfloor = 8$, $t = 1.859548$): $\text{CI}_{90\%} = [1.763745,\; 7.924849]$ menit.
- **Interpretasi:** Pada seluruh konvensi `df`, interval tidak memuat angka 0 (seluruhnya $> 1.76$ menit), sehingga terdapat perbedaan signifikan pada tingkat kepercayaan 90%.

---

## Fase 4 — Soal 10.2(c): Prosedur Dudewicz–Dalal ($\mathcal{DD}$)

Konstanta: $k = 2$, $n_0 = 20$, $P^* = 0.90$, $d^* = 0.4$ ($(d^*)^2 = 0.16$), $h_1 = 1.896$ ($h_1^2 = 3.5948$), $t_{19, 0.975} = 2.0930$.

### Tahap 1 (`Soal_10_2c_Tahap1.cfg` / `.dat`, $n_0 = 20$) & Tahap 2 (`Soal_10_2c_Tahap2_Z.cfg` seed `101/102`, `Soal_10_2c_Tahap2_K.cfg` seed `201/202`)

| Sistem | $\bar{X}_i^{(1)}(20)$ | $\text{HW}_{95,i}$ | $S_i^2(20)$ | Total $N_i$ | Tambahan ($N_i - 20$) | $\bar{X}_i^{(2)}$ | $W_{i1}$ | $W_{i2}$ | $\tilde{X}_i(N_i)$ (menit) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Zippytel ($M/M/1$)** | `4.9233` | `1.3676` | `8.5387` | `192` | `172` | `3.9279` | `0.1129` | `0.8871` | **`4.0403`** |
| **Klunkytel ($M/M/2$)** | `3.4065` | `1.1025` | `5.5496` | `125` | `105` | `3.4987` | `0.1784` | `0.8216` | **`3.4823`** |

### Keputusan Akhir
- Sistem dengan nilai $\tilde{X}_i(N_i)$ paling kecil adalah **Klunkytel (M/M/2)** ($\tilde{X} = 3.4823$ menit vs. $4.0403$ menit; selisih sampel $= 0.5580$ menit).
- **Catatan Jaminan $P(\text{CS})$:** Dengan $\mu_{[1]} \le \mu_{[2]}$ menyatakan ekspektasi sejati terurut kedua sistem ($\mu_{[2]} - \mu_{[1]} = |\mu_1 - \mu_2|$), jaminan $P(\text{CS}) \ge P^* = 0.90$ adalah jaminan pra-pengamatan bersyarat pada wilayah preferensi $\mu_{[2]} - \mu_{[1]} \ge d^* = 0.40$ menit (bukan probabilitas posterior pasca-data), sedangkan $\mu_{[2]} - \mu_{[1]} < d^*$ merupakan zona indiferensi; jaminan ini bersifat aproksimasi terhadap kecondongan kanan distribusi waktu tunggu $d(100)$.

---

## Checklist Verifikasi (Semua Terpenuhi)
- [x] `Master_10_2.cfg` selesai dibuat dan lolos uji 1 replikasi (`NumberProcessed = 100` di `Sink_Z` dan `Sink_K`).
- [x] `RandomSeed` seluruh distribusi Zippytel (`11, 12`) dan Klunkytel (`21, 22`) sudah berbeda.
- [x] **10.2(a):** File `Soal_10_2a.dat` tersimpan dan $90\%$ CI Paired-$t$ selesai dihitung.
- [x] **10.2(b):** File `Soal_10_2b_Z.dat` ($n_1=5$) dan `Soal_10_2b_K.dat` ($n_2=10$) tersimpan, $\hat{f}$ dan $90\%$ CI Welch selesai dihitung.
- [x] **10.2(c) Tahap 1:** File `Soal_10_2c_Tahap1.dat` ($n_0=20$) tersimpan, $S_1^2, S_2^2, N_1, N_2$ selesai dihitung.
- [x] **10.2(c) Tahap 2:** `RandomSeed` diganti (`101, 102` dan `201, 202`), simulasi tambahan selesai dijalankan, dan $\tilde{X}_1, \tilde{X}_2$ telah dibandingkan.
