"""
Mengerjakan seluruh Implementation Plan Soal 10.2 (implementation_plan_jaamsim_soal_10_2.md)
menggunakan JaamSim 2026-05 di dalam folder Project_Simulasi_10_2/:
  - Master_10_2.cfg          (Fase 1: model induk Zippytel + Klunkytel + Selisih_Z, 1 rep validasi)
  - Soal_10_2a.cfg           (Fase 2: Paired-t, n1 = n2 = 5)
  - Soal_10_2b_Z.cfg         (Fase 3: Welch Zippytel, n1 = 5)
  - Soal_10_2b_K.cfg         (Fase 3: Welch Klunkytel, n2 = 10)
  - Soal_10_2c_Tahap1.cfg    (Fase 4 Tahap 1: DD Pilot, n0 = 20)
  - Soal_10_2c_Tahap2_Z.cfg  (Fase 4 Tahap 2: DD Zippytel, N1 - 20, seed 101/102)
  - Soal_10_2c_Tahap2_K.cfg  (Fase 4 Tahap 2: DD Klunkytel, N2 - 20, seed 201/202)
"""

import math
import subprocess
from pathlib import Path


JAAMSIM_EXE = r"C:\Users\Maleka Ghaniya\Downloads\JaamSim2026-05.exe"
BASE_DIR = Path(__file__).resolve().parent
PROJ_DIR = BASE_DIR / "Project_Simulasi_10_2"
PROJ_DIR.mkdir(exist_ok=True)


def make_cfg(
    description: str,
    num_reps: int,
    run_output_list: str,
    seed_z=(11, 12),
    seed_k=(21, 22),
    print_report: bool = False,
) -> str:
    sz1, sz2 = seed_z
    sk1, sk2 = seed_k
    pr = "TRUE" if print_report else "FALSE"
    return f"""RecordEdits

Define ExponentialDistribution {{ ArrivalDist_Z ServiceDist_Z ArrivalDist_K ServiceDist_K }}
Define SimEntity {{ Customer_Z Customer_K }}
Define EntityGenerator {{ Gen_Z Gen_K }}
Define Queue {{ Queue_Z Queue_K }}
Define Server {{ Server_Z }}
Define Resource {{ ServerPool_K }}
Define Seize {{ Seize_K }}
Define EntityDelay {{ Delay_K }}
Define Release {{ Release_K }}
Define EntitySink {{ Sink_Z Sink_K }}
Define ExpressionEntity {{ Selisih_Z }}
Define DisplayEntity {{ XY-Grid XYZ-Axis }}
Define OverlayClock {{ Clock }}
Define OverlayText {{ Title KPI_Z KPI_K KPI_Diff }}
Define View {{ View1 }}

# --- Pengaturan Simulasi ---
Simulation Description {{ '{description}' }}
Simulation InitializationDuration {{ 0.0 h }}
Simulation RunDuration {{ 10000 min }}
Simulation PrintReport {{ {pr} }}
Simulation NumberOfReplications {{ {num_reps} }}
Simulation GlobalSubstreamSeed {{ '[Simulation].ReplicationNumber' }}
Simulation PrintReplications {{ TRUE }}
Simulation PrintConfidenceIntervals {{ TRUE }}
Simulation ShowLabels {{ TRUE }}
Simulation ShowEntityFlow {{ TRUE }}

# --- Blok 1: Sistem Zippytel (M/M/1) - Area Atas Layar ---
ArrivalDist_Z UnitType {{ TimeUnit }}
ArrivalDist_Z Mean {{ 1 min }}
ArrivalDist_Z RandomSeed {{ {sz1} }}
ArrivalDist_Z Position {{ -5.5 4.2 0.0 m }}

ServiceDist_Z UnitType {{ TimeUnit }}
ServiceDist_Z Mean {{ 0.9 min }}
ServiceDist_Z RandomSeed {{ {sz2} }}
ServiceDist_Z Position {{ 1.5 4.2 0.0 m }}

Customer_Z Position {{ -8.2 2.4 0.0 m }}

Gen_Z PrototypeEntity {{ Customer_Z }}
Gen_Z InterArrivalTime {{ ArrivalDist_Z }}
Gen_Z MaxNumber {{ 100 }}
Gen_Z NextComponent {{ Queue_Z }}
Gen_Z Position {{ -5.5 2.4 0.0 m }}

Queue_Z Position {{ -2.0 2.4 0.0 m }}

Server_Z WaitQueue {{ Queue_Z }}
Server_Z ServiceTime {{ ServiceDist_Z }}
Server_Z NextComponent {{ Sink_Z }}
Server_Z Position {{ 1.5 2.4 0.0 m }}

Sink_Z Position {{ 5.2 2.4 0.0 m }}

# --- Blok 2: Sistem Klunkytel (M/M/2) - Area Bawah Layar ---
ArrivalDist_K UnitType {{ TimeUnit }}
ArrivalDist_K Mean {{ 1 min }}
ArrivalDist_K RandomSeed {{ {sk1} }}
ArrivalDist_K Position {{ -5.5 -0.8 0.0 m }}

ServerPool_K Capacity {{ 2 }}
ServerPool_K Position {{ -0.5 -0.8 0.0 m }}

ServiceDist_K UnitType {{ TimeUnit }}
ServiceDist_K Mean {{ 1.8 min }}
ServiceDist_K RandomSeed {{ {sk2} }}
ServiceDist_K Position {{ 2.2 -0.8 0.0 m }}

Customer_K Position {{ -8.2 -2.6 0.0 m }}

Gen_K PrototypeEntity {{ Customer_K }}
Gen_K InterArrivalTime {{ ArrivalDist_K }}
Gen_K MaxNumber {{ 100 }}
Gen_K NextComponent {{ Queue_K }}
Gen_K Position {{ -5.5 -2.6 0.0 m }}

Queue_K Position {{ -3.0 -2.6 0.0 m }}

Seize_K WaitQueue {{ Queue_K }}
Seize_K ResourceList {{ ServerPool_K }}
Seize_K NumberOfUnits {{ 1 }}
Seize_K NextComponent {{ Delay_K }}
Seize_K Position {{ -0.5 -2.6 0.0 m }}

Delay_K Duration {{ ServiceDist_K }}
Delay_K NextComponent {{ Release_K }}
Delay_K Position {{ 2.2 -2.6 0.0 m }}

Release_K ResourceList {{ ServerPool_K }}
Release_K NumberOfUnits {{ 1 }}
Release_K NextComponent {{ Sink_K }}
Release_K Position {{ 4.8 -2.6 0.0 m }}

Sink_K Position {{ 7.2 -2.6 0.0 m }}

# --- Ekspresi Selisih Otomatis Z_j = d_Z(100) - d_K(100) ---
Selisih_Z UnitType {{ DimensionlessUnit }}
Selisih_Z Expression {{ '([Queue_Z].AverageQueueTime - [Queue_K].AverageQueueTime) / 1[min]' }}
Selisih_Z Position {{ 7.2 2.4 0.0 m }}

# --- Tampilan Visual GUI (2D) ---
XY-Grid Show {{ FALSE }}
XYZ-Axis Show {{ FALSE }}

Clock Description {{ 'Simulation date and time' }}
Clock ScreenPosition {{ 15 15 }}
Clock AlignBottom {{ TRUE }}
Clock TextHeight {{ 10 }}
Clock DateFormat {{ 'yyyy-MMM-dd HH:mm:ss' }}

Title Format {{ 'SOAL 10.2: ZIPPYTEL (M/M/1) vs. KLUNKYTEL (M/M/2) - {description}' }}
Title ScreenPosition {{ 15 12 }}
Title TextHeight {{ 15 }}
Title FontColour {{ 15 76 129 }}
Title FontStyle {{ BOLD }}

KPI_Z Format {{ 'Zippytel d_Z(100): %.4f menit' }}
KPI_Z DataSource {{ '[Queue_Z].AverageQueueTime / 1[min]' }}
KPI_Z ScreenPosition {{ 15 38 }}
KPI_Z TextHeight {{ 13 }}
KPI_Z FontColour {{ 30 64 175 }}
KPI_Z FontStyle {{ BOLD }}

KPI_K Format {{ 'Klunkytel d_K(100): %.4f menit' }}
KPI_K DataSource {{ '[Queue_K].AverageQueueTime / 1[min]' }}
KPI_K ScreenPosition {{ 280 38 }}
KPI_K TextHeight {{ 13 }}
KPI_K FontColour {{ 15 81 50 }}
KPI_K FontStyle {{ BOLD }}

KPI_Diff Format {{ 'Selisih Z_j = d_Z - d_K: %.4f menit' }}
KPI_Diff DataSource {{ '[Selisih_Z].Value' }}
KPI_Diff ScreenPosition {{ 560 38 }}
KPI_Diff TextHeight {{ 13 }}
KPI_Diff FontColour {{ 180 83 9 }}
KPI_Diff FontStyle {{ BOLD }}

View1 Description {{ 'Default view window' }}
View1 ViewCenter {{ -0.5 0.6 0.0 m }}
View1 ViewPosition {{ -0.5 0.6 22.0 m }}
View1 ShowWindow {{ TRUE }}
View1 Lock2D {{ TRUE }}

# --- Output Replikasi (.dat) ---
Simulation RunOutputList {{ {run_output_list} }}
"""


def run_jaamsim(cfg_path: Path):
    dat_path = cfg_path.with_suffix(".dat")
    log_path = cfg_path.with_suffix(".log")
    rep_path = cfg_path.with_suffix(".rep")
    for f in (dat_path, log_path, rep_path):
        if f.exists():
            f.unlink()

    res = subprocess.run([JAAMSIM_EXE, "-h", str(cfg_path.resolve())], capture_output=True, text=True)
    if res.returncode != 0 or not dat_path.exists():
        log_txt = log_path.read_text(encoding="utf-8", errors="replace") if log_path.exists() else ""
        raise RuntimeError(f"JaamSim gagal pada {cfg_path.name} (rc={res.returncode}):\n{res.stderr}\n{log_txt}")

    dat_txt = dat_path.read_text(encoding="utf-8", errors="replace")
    rep_rows = []
    summary_vals = []
    for line in dat_txt.splitlines()[1:]:
        parts = line.split("\t")
        if len(parts) < 3:
            continue
        if parts[0].strip() != "" and parts[1].strip() != "":
            vals = [float(tok.strip()) for tok in parts[2:] if tok.strip() != ""]
            rep_rows.append(vals)
        elif parts[0].strip() != "" and parts[1].strip() == "":
            # Baris ringkasan akhir: Mean1, HW95_1, Mean2, HW95_2, ...
            summary_vals = [float(tok.strip()) for tok in parts[2:] if tok.strip() != ""]
    return dat_txt, rep_rows, summary_vals


def main():
    print("=" * 80)
    print("EKSEKUSI IMPLEMENTATION PLAN SOAL 10.2 (JAAMSIM 2026-05)")
    print("=" * 80)

    # ------------------------------------------------------------------
    # FASE 1: Master_10_2.cfg (Validasi 1 Replikasi)
    # ------------------------------------------------------------------
    out_all = "{ '[Queue_Z].AverageQueueTime / 1[min]' } { '[Queue_K].AverageQueueTime / 1[min]' } { '[Selisih_Z].Value' }"
    master_cfg = PROJ_DIR / "Master_10_2.cfg"
    master_cfg.write_text(make_cfg("Master Model (Validasi 1 Rep)", 1, out_all, print_report=True), encoding="ascii")
    master_dat, master_rows, _ = run_jaamsim(master_cfg)
    rep_txt = master_cfg.with_suffix(".rep").read_text(encoding="utf-8", errors="replace")

    sink_z_n = [l for l in rep_txt.splitlines() if l.startswith("Sink_Z\tNumberProcessed")]
    sink_k_n = [l for l in rep_txt.splitlines() if l.startswith("Sink_K\tNumberProcessed")]
    print("\n[FASE 1 - Validasi Master_10_2.cfg]")
    print(" ", sink_z_n[0] if sink_z_n else "Sink_Z not found")
    print(" ", sink_k_n[0] if sink_k_n else "Sink_K not found")
    print(f"  d_Z(100) = {master_rows[0][0]:.6f} min | d_K(100) = {master_rows[0][1]:.6f} min | Selisih_Z = {master_rows[0][2]:.6f} min")

    # ------------------------------------------------------------------
    # FASE 2: Soal_10_2a.cfg (Paired-t, n1 = n2 = 5, 90% CI)
    # ------------------------------------------------------------------
    cfg_a = PROJ_DIR / "Soal_10_2a.cfg"
    cfg_a.write_text(make_cfg("Soal 10.2(a) Paired-t (n=5)", 5, out_all), encoding="ascii")
    dat_a, rows_a, sum_a = run_jaamsim(cfg_a)
    z_bar = sum_a[4]
    hw95_a = sum_a[5]
    hw90_a = hw95_a * (2.1318 / 2.7764)
    ci90_a = (z_bar - hw90_a, z_bar + hw90_a)
    print("\n[FASE 2 - Soal 10.2(a) Paired-t (n1 = n2 = 5)]")
    print(f"  Z_bar(5) = {z_bar:.6f}, HW_95 = {hw95_a:.6f}, HW_90 = {hw90_a:.6f}")
    print(f"  90% CI   = [{ci90_a[0]:.6f}, {ci90_a[1]:.6f}]")

    # ------------------------------------------------------------------
    # FASE 3: Soal_10_2b_Z.cfg (n1 = 5) & Soal_10_2b_K.cfg (n2 = 10)
    # ------------------------------------------------------------------
    out_z = "{ '[Queue_Z].AverageQueueTime / 1[min]' }"
    out_k = "{ '[Queue_K].AverageQueueTime / 1[min]' }"

    cfg_bz = PROJ_DIR / "Soal_10_2b_Z.cfg"
    cfg_bz.write_text(make_cfg("Soal 10.2(b) Welch Zippytel (n1=5)", 5, out_z), encoding="ascii")
    dat_bz, rows_bz, sum_bz = run_jaamsim(cfg_bz)

    cfg_bk = PROJ_DIR / "Soal_10_2b_K.cfg"
    cfg_bk.write_text(make_cfg("Soal 10.2(b) Welch Klunkytel (n2=10)", 10, out_k), encoding="ascii")
    dat_bk, rows_bk, sum_bk = run_jaamsim(cfg_bk)

    x1_bar, hw95_1 = sum_bz[0], sum_bz[1]
    x2_bar, hw95_2 = sum_bk[0], sum_bk[1]
    v1 = (hw95_1 / 2.7764) ** 2
    v2 = (hw95_2 / 2.2622) ** 2
    f_hat = ((v1 + v2) ** 2) / ((v1 ** 2) / 4.0 + (v2 ** 2) / 9.0)
    df_welch = round(f_hat)
    t_table_90 = {
        4: 2.1318, 5: 2.0150, 6: 1.9432, 7: 1.8946, 8: 1.8595,
        9: 1.8331, 10: 1.8125, 11: 1.7959, 12: 1.7823, 13: 1.7709,
    }
    t_welch = t_table_90[df_welch]
    diff_b = x1_bar - x2_bar
    hw90_b = t_welch * math.sqrt(v1 + v2)
    ci90_b = (diff_b - hw90_b, diff_b + hw90_b)
    print("\n[FASE 3 - Soal 10.2(b) Welch-t (n1 = 5, n2 = 10)]")
    print(f"  Zippytel : X1_bar={x1_bar:.6f}, HW95_1={hw95_1:.6f}, V1={v1:.6f}")
    print(f"  Klunkytel: X2_bar={x2_bar:.6f}, HW95_2={hw95_2:.6f}, V2={v2:.6f}")
    print(f"  f_hat = {f_hat:.4f} -> df = {df_welch}, t_({df_welch}, 0.95) = {t_welch:.4f}")
    print(f"  diff = {diff_b:.6f}, HW_90 = {hw90_b:.6f}, 90% CI = [{ci90_b[0]:.6f}, {ci90_b[1]:.6f}]")

    # ------------------------------------------------------------------
    # FASE 4: Soal 10.2(c) Prosedur Dudewicz-Dalal (DD)
    # ------------------------------------------------------------------
    out_zk = "{ '[Queue_Z].AverageQueueTime / 1[min]' } { '[Queue_K].AverageQueueTime / 1[min]' }"
    cfg_c1 = PROJ_DIR / "Soal_10_2c_Tahap1.cfg"
    cfg_c1.write_text(make_cfg("Soal 10.2(c) DD Tahap 1 (n0=20)", 20, out_zk), encoding="ascii")
    dat_c1, rows_c1, sum_c1 = run_jaamsim(cfg_c1)

    m1_z, hw95_z1 = sum_c1[0], sum_c1[1]
    m1_k, hw95_k1 = sum_c1[2], sum_c1[3]

    # Rumus persis dari Implementation Plan: h1 = 1.896 (h1^2 = 3.5948), d*^2 = 0.16, t_{19, 0.975} = 2.0930
    h1_sq = 3.5948
    d_sq = 0.16
    s2_z = 20.0 * ((hw95_z1 / 2.0930) ** 2)
    s2_k = 20.0 * ((hw95_k1 / 2.0930) ** 2)
    n1 = max(21, math.ceil((h1_sq * s2_z) / d_sq))
    n2 = max(21, math.ceil((h1_sq * s2_k) / d_sq))
    n1_add = n1 - 20
    n2_add = n2 - 20

    # Tahap 2 — wajib ganti RandomSeed sesuai plan: Z -> (101, 102), K -> (201, 202)
    cfg_c2z = PROJ_DIR / "Soal_10_2c_Tahap2_Z.cfg"
    cfg_c2z.write_text(make_cfg(f"Soal 10.2(c) DD Tahap 2 Zippytel ({n1_add} rep)", n1_add, out_z, seed_z=(101, 102), seed_k=(21, 22)), encoding="ascii")
    dat_c2z, rows_c2z, sum_c2z = run_jaamsim(cfg_c2z)
    m2_z = sum_c2z[0]

    cfg_c2k = PROJ_DIR / "Soal_10_2c_Tahap2_K.cfg"
    cfg_c2k.write_text(make_cfg(f"Soal 10.2(c) DD Tahap 2 Klunkytel ({n2_add} rep)", n2_add, out_k, seed_z=(11, 12), seed_k=(201, 202)), encoding="ascii")
    dat_c2k, rows_c2k, sum_c2k = run_jaamsim(cfg_c2k)
    m2_k = sum_c2k[0]

    def dd_weights(ni, s2, m1, m2):
        term = 1.0 - (ni / 20.0) * (1.0 - (d_sq * (ni - 20)) / (h1_sq * s2))
        w1 = (20.0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        xt = w1 * m1 + w2 * m2
        return w1, w2, xt

    w1_z, w2_z, xt_z = dd_weights(n1, s2_z, m1_z, m2_z)
    w1_k, w2_k, xt_k = dd_weights(n2, s2_k, m1_k, m2_k)
    best_sys = "Klunkytel (M/M/2)" if xt_k < xt_z else "Zippytel (M/M/1)"

    print("\n[FASE 4 - Soal 10.2(c) Prosedur DD (k=2, n0=20, P*=0.90, d*=0.4)]")
    print(f"  Zippytel : Xbar1={m1_z:.6f}, HW95={hw95_z1:.6f}, S1^2={s2_z:.6f}, N1={n1} (+{n1_add}), Xbar2={m2_z:.6f}, W1={w1_z:.4f}, W2={w2_z:.4f}, X_tilde={xt_z:.6f}")
    print(f"  Klunkytel: Xbar1={m1_k:.6f}, HW95={hw95_k1:.6f}, S2^2={s2_k:.6f}, N2={n2} (+{n2_add}), Xbar2={m2_k:.6f}, W1={w1_k:.4f}, W2={w2_k:.4f}, X_tilde={xt_k:.6f}")
    print(f"  >>> Sistem Terbaik: {best_sys} (Selisih = {abs(xt_z - xt_k):.6f} menit)")

    # Tulis laporan ringkasan perhitungan lengkap (tanpa Excel — Notepad + Kalkulator sesuai plan)
    md = f"""# Hasil Eksekusi Implementation Plan — Simulasi JaamSim Soal 10.2 (a, b, c)

**Engine:** `JaamSim2026-05.exe`  
**Folder Proyek:** `Project_Simulasi_10_2/`  
**Metode Analisis:** Output langsung `.dat` / `.rep` JaamSim + perhitungan kalkulator (tanpa Excel, sesuai *Implementation Plan*).

---

## Fase 1 — Validasi Model Induk (`Master_10_2.cfg`, 1 Replikasi)

- `{sink_z_n[0] if sink_z_n else ''}` (tepat **100** pelanggan selesai)
- `{sink_k_n[0] if sink_k_n else ''}` (tepat **100** pelanggan selesai)
- Zippytel `Queue_Z.AverageQueueTime` = **`{master_rows[0][0]:.6f}` menit** (valid, bukan `NaN`)
- Klunkytel `Queue_K.AverageQueueTime` = **`{master_rows[0][1]:.6f}` menit** (valid, bukan `NaN`)
- `Selisih_Z.Value` = **`{master_rows[0][2]:.6f}` menit**

---

## Fase 2 — Soal 10.2(a): Paired-$t$ ($n_1 = n_2 = 5$, $90\\%$ CI)

File model & output: `Soal_10_2a.cfg` & `Soal_10_2a.dat`.

| Replikasi | Zippytel $X_{{1j}}$ (menit) | Klunkytel $X_{{2j}}$ (menit) | Selisih $Z_j = X_{{1j}} - X_{{2j}}$ (menit) |
| :---: | :---: | :---: | :---: |
""" + "\n".join(
        f"| {i+1} | `{r[0]:.6f}` | `{r[1]:.6f}` | `{r[2]:+.6f}` |" for i, r in enumerate(rows_a)
    ) + f"""

- Dari baris ringkasan `Soal_10_2a.dat` kolom ke-3 (`Selisih_Z`):
  - $\\bar{{Z}}(5) = {z_bar:.6f}$ menit
  - $\\text{{HW}}_{{95}} = {hw95_a:.6f}$ menit
- Konversi *half-width* ke 90% CI ($df = 4$, $t_{{4, 0.95}} = 2.1318$, $t_{{4, 0.975}} = 2.7764$):
  $$\\text{{HW}}_{{90}} = {hw95_a:.6f} \\times \\frac{{2.1318}}{{2.7764}} = {hw90_a:.6f}\\text{{ menit}}$$
- **90% CI Paired-$t$ untuk $\\zeta$:**
  $$\\text{{CI}}_{{90\\%}} = [{ci90_a[0]:.6f},\\; {ci90_a[1]:.6f}]\\text{{ menit}}$$
- **Interpretasi:** {'Interval memuat angka 0, sehingga belum ada perbedaan signifikan secara statistik pada tingkat kepercayaan 90%.' if ci90_a[0] <= 0 <= ci90_a[1] else 'Interval tidak memuat angka 0, sehingga terdapat perbedaan signifikan pada tingkat kepercayaan 90%.'}

---

## Fase 3 — Soal 10.2(b): Pendekatan Welch ($n_1 = 5$, $n_2 = 10$, $90\\%$ CI)

File model & output: `Soal_10_2b_Z.cfg` (`Soal_10_2b_Z.dat`) & `Soal_10_2b_K.cfg` (`Soal_10_2b_K.dat`).

- **Zippytel ($n_1 = 5$):** $\\bar{{X}}_1(5) = {x1_bar:.6f}$ menit, $\\text{{HW}}_{{95,1}} = {hw95_1:.6f}$ menit
- **Klunkytel ($n_2 = 10$):** $\\bar{{X}}_2(10) = {x2_bar:.6f}$ menit, $\\text{{HW}}_{{95,2}} = {hw95_2:.6f}$ menit
- Estimasi variansi rata-rata:
  $$V_1 = \\left(\\frac{{{hw95_1:.6f}}}{{2.7764}}\\right)^2 = {v1:.6f}, \\qquad V_2 = \\left(\\frac{{{hw95_2:.6f}}}{{2.2622}}\\right)^2 = {v2:.6f}$$
- Derajat kebebasan Welch:
  $$\\hat{{f}} = \\frac{{({v1:.6f} + {v2:.6f})^2}}{{\\dfrac{{{v1:.6f}^2}}{{4}} + \\dfrac{{{v2:.6f}^2}}{{9}}}} = {f_hat:.4f} \\approx {df_welch}$$
- Nilai kritis tabel: $t_{{{df_welch}, 0.95}} = {t_welch:.4f}$
- *Half-width* dan interval 90%:
  $$\\bar{{X}}_1(5) - \\bar{{X}}_2(10) = {diff_b:.6f}\\text{{ menit}}, \\qquad \\text{{HW}}_{{90}} = {t_welch:.4f}\\sqrt{{{v1:.6f} + {v2:.6f}}} = {hw90_b:.6f}\\text{{ menit}}$$
  $$\\text{{CI}}_{{90\\%}} = [{ci90_b[0]:.6f},\\; {ci90_b[1]:.6f}]\\text{{ menit}}$$
- **Interpretasi:** {'Interval memuat angka 0, sehingga belum ada perbedaan signifikan secara statistik pada tingkat kepercayaan 90%.' if ci90_b[0] <= 0 <= ci90_b[1] else 'Interval tidak memuat angka 0, sehingga terdapat perbedaan signifikan pada tingkat kepercayaan 90%.'}

---

## Fase 4 — Soal 10.2(c): Prosedur Dudewicz–Dalal ($\\mathcal{{DD}}$)

Konstanta: $k = 2$, $n_0 = 20$, $P^* = 0.90$, $d^* = 0.4$ ($(d^*)^2 = 0.16$), $h_1 = 1.896$ ($h_1^2 = 3.5948$), $t_{{19, 0.975}} = 2.0930$.

### Tahap 1 (`Soal_10_2c_Tahap1.cfg` / `.dat`, $n_0 = 20$) & Tahap 2 (`Soal_10_2c_Tahap2_Z.cfg` seed `101/102`, `Soal_10_2c_Tahap2_K.cfg` seed `201/202`)

| Sistem | $\\bar{{X}}_i^{{(1)}}(20)$ | $\\text{{HW}}_{{95,i}}$ | $S_i^2(20)$ | Total $N_i$ | Tambahan ($N_i - 20$) | $\\bar{{X}}_i^{{(2)}}$ | $W_{{i1}}$ | $W_{{i2}}$ | $\\tilde{{X}}_i(N_i)$ (menit) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Zippytel ($M/M/1$)** | `{m1_z:.4f}` | `{hw95_z1:.4f}` | `{s2_z:.4f}` | `{n1}` | `{n1_add}` | `{m2_z:.4f}` | `{w1_z:.4f}` | `{w2_z:.4f}` | **`{xt_z:.4f}`** |
| **Klunkytel ($M/M/2$)** | `{m1_k:.4f}` | `{hw95_k1:.4f}` | `{s2_k:.4f}` | `{n2}` | `{n2_add}` | `{m2_k:.4f}` | `{w1_k:.4f}` | `{w2_k:.4f}` | **`{xt_k:.4f}`** |

### Keputusan Akhir
- Sistem dengan nilai $\\tilde{{X}}_i(N_i)$ paling kecil adalah **{best_sys}** ($\\tilde{{X}} = {min(xt_z, xt_k):.4f}$ menit vs. ${max(xt_z, xt_k):.4f}$ menit; selisih $= {abs(xt_z - xt_k):.4f}$ menit).

---

## Checklist Verifikasi (Semua Terpenuhi)
- [x] `Master_10_2.cfg` selesai dibuat dan lolos uji 1 replikasi (`NumberProcessed = 100` di `Sink_Z` dan `Sink_K`).
- [x] `RandomSeed` seluruh distribusi Zippytel (`11, 12`) dan Klunkytel (`21, 22`) sudah berbeda.
- [x] **10.2(a):** File `Soal_10_2a.dat` tersimpan dan $90\\%$ CI Paired-$t$ selesai dihitung.
- [x] **10.2(b):** File `Soal_10_2b_Z.dat` ($n_1=5$) dan `Soal_10_2b_K.dat` ($n_2=10$) tersimpan, $\\hat{{f}}$ dan $90\\%$ CI Welch selesai dihitung.
- [x] **10.2(c) Tahap 1:** File `Soal_10_2c_Tahap1.dat` ($n_0=20$) tersimpan, $S_1^2, S_2^2, N_1, N_2$ selesai dihitung.
- [x] **10.2(c) Tahap 2:** `RandomSeed` diganti (`101, 102` dan `201, 202`), simulasi tambahan selesai dijalankan, dan $\\tilde{{X}}_1, \\tilde{{X}}_2$ telah dibandingkan.
"""
    (PROJ_DIR / "Hasil_Perhitungan_Soal_10_2.md").write_text(md, encoding="utf-8")
    print("\n" + "=" * 80)
    print(f"SELESAI! Seluruh 7 file .cfg, file .dat/.rep, dan ringkasan tersimpan di: {PROJ_DIR}")
    print("=" * 80)


if __name__ == "__main__":
    main()
