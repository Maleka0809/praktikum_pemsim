---
title: Perbandingan Hasil Kelompok (JaamSim) vs Analisis Lokal (Python DES)
aliases:
  - Perbandingan Analisis Lokal
  - Audit Metodologi
tags:
  - comparison
  - methodology
  - jaamsim
  - python-des
  - steady-state
category: comparison
case: all
tool: JaamSim 2026-05 vs Python NumPy/SciPy
status: verified
source_ref: SIMULATION_PROJECT/verified_results.json
---

# Perbandingan `praktikum_pemsim` (JaamSim) vs `Final Project/` (Python DES Lokal)

Kembali ke [[00 Atlas]] | Terkait [[02 Soal 10.2 - ATM Zippytel vs Klunkytel]] dan [[03 Soal 10.4 - Job-Shop 5 Stasiun]].

> [!abstract] Temuan Utama Audit Silang
> Meskipun kedua proyek memakai **skema PRNG berbeda, engine simulasi berbeda, dan definisi estimator Soal 10.4 berbeda**, seluruh kesimpulan keputusan utama tetap **konvergen**:
> - **Soal 10.2:** Sampel kecil ($n=5$ dan $n=5,10$) menghasilkan 90% CI lebar yang memuat $0$ (pada *seed* lokal maupun *seed* JaamSim), dan Prosedur $\mathcal{DD}$ sama-sama memilih **Klunkytel ($M/M/2$)** dengan $\tilde{X}_2 \approx 3{,}69\text{--}3{,}74$ menit ($\text{selisih} < d^* = 0{,}40$ menit).
> - **Soal 10.4:** Prosedur $\mathcal{DD}$ pada kedua analisis sama-sama memilih **Tambah 1 Mesin di Stasiun 2 (Alt B)** dengan $\tilde{X}_2 \approx 7{,}94\text{--}8{,}03$ jam ($N_2 = 23\text{--}25$ replikasi), unggul meyakinkan ($> d^* = 1{,}0$ jam) atas Tambah WS4 dan Tambah WS1.

## 1. Perbandingan Kuantitatif Hasil

### Soal 10.2 (ATM Zippytel vs Klunkytel)

| Eksperimen / Metrik | Kelompok (`praktikum_pemsim`, JaamSim 2026-05) | Lokal (`Final Project/`, Python `heapq`) | Catatan Perbandingan |
| :--- | :--- | :--- | :--- |
| **10.2(a) Paired-$t$ 90% CI** ($n_1=n_2=5$) | $\bar{Z}=1{,}5745$; `[-1.2717, 4.4207]` mnt | $\bar{Z}=1{,}6465$; `[-5.0985, 8.3916]` mnt | Keduanya memuat $0$ |
| **10.2(b) Welch-$t$ 90% CI** ($n_1=5, n_2=10$) | $\text{diff}=-0{,}3662$, $df=9$; `[-3.3465, 2.6142]` | $\text{diff}=3{,}8063$, $df=4{,}9288$; `[-0.4580, 8.0706]` | Keduanya memuat $0$; variasi sampel kecil sangat tinggi |
| **10.2(c) DD Zippytel** ($N_1, \tilde{X}_1$) | $N_1 = 133$, $S_1^2=5{,}8888$, $W_1=0{,}1762$, **$\tilde{X}_1=3{,}9732$ mnt** | $N_1 = 162$, $S_1^2=7{,}1727$, $W_1=0{,}1473$, **$\tilde{X}_1=3{,}9794$ mnt** | Selisih $\tilde{X}_1$ hanya $0{,}0062$ mnt |
| **10.2(c) DD Klunkytel** ($N_2, \tilde{X}_2$) | $N_2 = 65$, $S_2^2=2{,}8663$, $W_2=0{,}3523$, **$\tilde{X}_2=3{,}7411$ mnt** | $N_2 = 197$, $S_2^2=8{,}7643$, $W_2=0{,}1078$, **$\tilde{X}_2=3{,}6927$ mnt** | Keduanya memilih **Klunkytel** ($\text{diff} < d^*$) |
| **Benchmark Teoretis Law (*Ex. 10.1*)** | Rujukan buku: $4{,}13$ vs $3{,}70$ mnt | Rekursi Markov eksak: $4{,}1342$ vs $3{,}7000$ mnt | Terverifikasi presisi ($10{,}000$ rep validasi) |

### Soal 10.4 (Job-Shop 5 Stasiun, `warm = 80 h`, `obs = 720 h`)

| Konfigurasi | Kelompok (`praktikum_pemsim`, JaamSim) | Lokal (`Final Project/research/`, Python) |
| :--- | :--- | :--- |
| **Baseline** `[3,2,4,3,1]` | $20$ rep: $12{,}4718$ jam ($S=4{,}0706$) | $100$ rep validasi: $13{,}2090$ jam (`[12.3769, 14.0411]`) |
| **Alt A (+WS1)** `[4,2,4,3,1]` | $N_1 = 186$, $S_1^2=33{,}7982$, **$\tilde{X}_1 = 10{,}3555$ jam** | $N_1 = 75$, $S_1^2=13{,}6300$, **$\tilde{X}_1 = 10{,}0183$ jam** ($100$-rep val: $9{,}5431$) |
| **Alt B (+WS2)** `[3,3,4,3,1]` | $N_2 = 23$, $S_2^2=4{,}0151$, **$\tilde{X}_2 = 8{,}0321$ jam** | $N_2 = 25$, $S_2^2=4{,}5436$, **$\tilde{X}_2 = 7{,}9422$ jam** ($100$-rep val: $8{,}0604$) |
| **Alt C (+WS4)** `[3,2,4,4,1]` | $N_3 = 110$, $S_3^2=20{,}0123$, **$\tilde{X}_3 = 9{,}3348$ jam** | $N_3 = 130$, $S_3^2=23{,}5488$, **$\tilde{X}_3 = 10{,}0268$ jam** ($100$-rep val: $9{,}8788$) |
| **Pemenang $\mathcal{DD}$** | **Alt B (+WS2)** (unggul $1{,}3027$ jam $> d^*$) | **Alt B (+WS2)** (unggul $2{,}0761$ jam $> d^*$) |

## 2. Perbedaan Metodologis Penting

1. **Generator Bilangan Acak & Skema Seed:**
   - *Kelompok (`praktikum_pemsim`):* `JaamSim 2026-05` menggunakan `RandomSeed` per objek distribusi + `GlobalSubstreamSeed = [Simulation].ReplicationNumber + offset` (offset terpisah `100..40000`). Selain itu, skrip prototipe awal [simulasi_law_10_2_dan_10_4.py](../simulasi_law_10_2_dan_10_4.py) di root repo memakai `simpy` + `random.Random(10201..10403)`.
   - *Lokal (`Final Project/`):* `analyze_project.py` memakai `numpy.random.default_rng(SeedSequence([20261118, exp, scenario, rep, s]))` dengan stream terpisah untuk kedatangan, tipe *job*, dan waktu layanan.
2. **Waktu Kedatangan Pelanggan Pertama (Soal 10.2):**
   - *Kelompok (JaamSim):* `ArrivalGen FirstArrivalTime { ArrivalDist }` sehingga pelanggan pertama datang pada $t_1 \sim \text{Exp}(1{,}0)$.
   - *Lokal (Python):* `times = np.r_[0, np.cumsum(inter)]` sehingga pelanggan pertama tiba pada $t_1 = 0$ sesuai teks Law *Example 10.1* / §1.4. Karena sistem dimulai kosong dan *idle*, pelanggan ke-1 memiliki delay $0$ pada kedua implementasi dan selisih antar-kedatangan berikutnya sama-sama $\text{Exp}(1{,}0)$ i.i.d., sehingga distribusi $d(100)$ identik secara teoretis.
3. **Pembulatan Derajat Kebebasan Welch-$t$ (Soal 10.2b):**
   - *Kelompok:* Membulatkan $\hat{f} = 9{,}1399 \to df = 9$ sesuai langkah manual Law §10.2.2 (`ROUND(G13,0)` di `Analysis_Welch_t.xlsx`).
   - *Lokal:* Menggunakan $df$ kontinu langsung dari `scipy.stats.ttest_ind(..., equal_var=False)` ($\hat{f} = 4{,}9288$).
4. **Definisi Estimator Delay Job-Shop (Soal 10.4):**
   - *Kelompok (JaamSim `StatType1..3` + SimPy awal):* Mengukur `this.obj.TotalDelay` saat *job* **menyelesaikan seluruh rutenya** (`ExitBranch`) pada jendela pengamatan $[80, 800)$ jam, lalu membobotkan rata-rata per tipe dengan $(0{,}30;\; 0{,}50;\; 0{,}20)$ (*completed-job estimator*).
   - *Lokal (`analyze_project.py`):* Mengikuti estimator buku **Law Fig. 2.45** berbasis **task-start** — menghitung rata-rata waktu tunggu per tugas yang mulai dilayani pada $[80, 800)$ untuk tiap tipe, mengalikan dengan panjang rute $(4, 3, 5)$, lalu membobotkan dengan $(0{,}30;\; 0{,}50;\; 0{,}20)$.
   - *Verifikasi Empiris (`steadystate_check.md`):* Pengujian berpasangan di `Final Project/research/check_steadystate_perjob.py` ($N=60$) membuktikan bahwa perbedaan antara `Task(2.45)` dan `CompJob(W)` pada horizon $720\text{--}1440$ jam sangat kecil (`< 0,03` jam atau `< 0,35%`, jauh di bawah $d^* = 1{,}0$ jam).
5. **Temuan Kritis Kecukupan *Warm-Up* 80 Jam (`steadystate_check.md`):**
   - Kedua laporan sama-sama mewaspadai bahwa *warm-up* $80$ jam pada utilisasi WS2 $\rho_2 = 0{,}99$ berpotensi menyisakan bias transien.
   - Uji lanjutan hingga $5120$ jam ($N=40$) di `Final Project/research/steadystate_check.md` menunjukkan bahwa **hanya Alt B (+WS2)** yang stabil ($10{,}5696$ jam pada `[2560, 5120)`), sedangkan Alt A (+WS1) dan Alt C (+WS4) terus mengalami penumpukan antrean di WS2 hingga akhir $5120$ jam ($23{,}84$ jam dan $19{,}29$ jam pada `[4480, 5120)`). Dengan demikian, rekomendasi **Alt B (+WS2)** justru **semakin menguat** ketika keterbatasan *warm-up* $80$ jam dan perbedaan estimator dihapuskan.
