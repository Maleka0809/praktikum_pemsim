"""
Membangun struktur folder SIMULATION_PROJECT/ sesuai Implementation Plan (Bagian 21),
menyimpan seluruh file model .cfg JaamSim (termasuk versi 1-replikasi untuk pratinjau GUI
bebas NaN), menjalankan seluruh eksperimen di JaamSim2026-05.exe (-h), menyimpan seluruh
output mentah (.dat dan .rep) secara terpisah per eksperimen, dan memverifikasi 0 NaN.
"""

import json
import math
import subprocess
import time
from pathlib import Path
from scipy import stats

# Impor pembuat .cfg yang sudah tervalidasi dari jalankan_jaamsim.py
from jalankan_jaamsim import (
    JAAMSIM_EXE,
    make_zippytel_cfg,
    make_klunkytel_cfg,
    make_jobshop_cfg,
    sample_stats,
)


BASE_DIR = Path(__file__).resolve().parent.parent
PROJ_DIR = BASE_DIR / "SIMULATION_PROJECT"

# Struktur folder sesuai Bagian 21 Implementation Plan
DIRS = {
    "s2_model": PROJ_DIR / "SOAL_10_2" / "MODEL",
    "s2_out_a": PROJ_DIR / "SOAL_10_2" / "OUTPUT" / "Part_A_Paired_t",
    "s2_out_b": PROJ_DIR / "SOAL_10_2" / "OUTPUT" / "Part_B_Welch_t",
    "s2_out_c": PROJ_DIR / "SOAL_10_2" / "OUTPUT" / "Part_C_DD",
    "s2_excel": PROJ_DIR / "SOAL_10_2" / "EXCEL",
    "s2_report": PROJ_DIR / "SOAL_10_2" / "REPORT",
    "s4_model": PROJ_DIR / "SOAL_10_4" / "MODEL",
    "s4_out_base": PROJ_DIR / "SOAL_10_4" / "OUTPUT" / "Baseline",
    "s4_out_a": PROJ_DIR / "SOAL_10_4" / "OUTPUT" / "AltA_WS1",
    "s4_out_b": PROJ_DIR / "SOAL_10_4" / "OUTPUT" / "AltB_WS2",
    "s4_out_c": PROJ_DIR / "SOAL_10_4" / "OUTPUT" / "AltC_WS4",
    "s4_excel": PROJ_DIR / "SOAL_10_4" / "EXCEL",
    "s4_report": PROJ_DIR / "SOAL_10_4" / "REPORT",
    "final_report": PROJ_DIR / "FINAL_REPORT",
    "figures": PROJ_DIR / "FINAL_REPORT" / "figures",
}


def add_gui_flags(cfg_text: str, print_report: bool = False) -> str:
    extra = "Simulation ShowLabels { TRUE }\nSimulation ShowEntityFlow { TRUE }\n"
    if print_report:
        cfg_text = cfg_text.replace("Simulation PrintReport { FALSE }", "Simulation PrintReport { TRUE }")
    if "Simulation ShowLabels" not in cfg_text:
        cfg_text = cfg_text.replace(
            "Simulation PrintReport { TRUE }\n" if print_report else "Simulation PrintReport { FALSE }\n",
            ("Simulation PrintReport { TRUE }\n" if print_report else "Simulation PrintReport { FALSE }\n") + extra,
        )
    return cfg_text


def run_cfg_and_parse(cfg_path: Path, keep_cfg: bool = False):
    """Menjalankan JaamSim headless (-h), menyimpan .dat/.rep, memverifikasi 0 NaN."""
    dat_path = cfg_path.with_suffix(".dat")
    log_path = cfg_path.with_suffix(".log")
    rep_path = cfg_path.with_suffix(".rep")
    for f in (dat_path, log_path, rep_path):
        if f.exists():
            f.unlink()

    res = subprocess.run(
        [JAAMSIM_EXE, "-h", str(cfg_path.resolve())],
        capture_output=True,
        text=True,
    )
    if res.returncode != 0 or not dat_path.exists():
        log_txt = log_path.read_text(encoding="utf-8", errors="replace") if log_path.exists() else ""
        raise RuntimeError(f"JaamSim gagal pada {cfg_path.name} (rc={res.returncode}):\n{res.stderr}\n{log_txt}")

    rows = []
    for line in dat_path.read_text(encoding="utf-8", errors="replace").splitlines()[1:]:
        parts = line.split("\t")
        if len(parts) < 3 or parts[0].strip() == "" or parts[1].strip() == "":
            continue
        vals = []
        for tok in parts[2:]:
            tok = tok.strip()
            if tok != "":
                v = float(tok)
                if math.isnan(v) or math.isinf(v):
                    raise ValueError(f"Terdeteksi nilai NaN/Inf pada {dat_path.name}: {line}")
                vals.append(v)
        rows.append(vals)

    if log_path.exists():
        log_path.unlink()
    if not keep_cfg and cfg_path.exists():
        cfg_path.unlink()
    return rows


def main():
    t0 = time.time()
    for d in DIRS.values():
        d.mkdir(parents=True, exist_ok=True)

    print("=" * 80)
    print("MEMBANGUN SIMULATION_PROJECT & MENJALANKAN VALIDASI + EKSPERIMEN JAAMSIM")
    print("=" * 80)

    # ------------------------------------------------------------------
    # SOAL 10.2: Validasi 1-replikasi (.rep & pratinjau GUI bebas NaN)
    # ------------------------------------------------------------------
    prev_z = DIRS["s2_model"] / "Preview_1Rep_Zippytel.cfg"
    prev_z.write_text(add_gui_flags(make_zippytel_cfg(1, seed_offset=500, base_seed=121), print_report=True), encoding="ascii")
    val_z = run_cfg_and_parse(prev_z, keep_cfg=True)
    # Pindahkan .dat dan .rep validasi ke OUTPUT/Part_C_DD sebagai bukti validasi
    for ext in (".dat", ".rep"):
        src = prev_z.with_suffix(ext)
        if src.exists():
            dst = DIRS["s2_out_c"] / f"Zippytel_Validation_1Rep{ext}"
            src.replace(dst)

    prev_k = DIRS["s2_model"] / "Preview_1Rep_Klunkytel.cfg"
    prev_k.write_text(add_gui_flags(make_klunkytel_cfg(1, seed_offset=600, base_seed=221), print_report=True), encoding="ascii")
    val_k = run_cfg_and_parse(prev_k, keep_cfg=True)
    for ext in (".dat", ".rep"):
        src = prev_k.with_suffix(ext)
        if src.exists():
            dst = DIRS["s2_out_c"] / f"Klunkytel_Validation_1Rep{ext}"
            src.replace(dst)

    assert int(round(val_z[0][1])) == 100 and int(round(val_k[0][1])) == 100, "Jumlah pelanggan validasi 10.2 != 100!"
    print(f"[Validasi 10.2 OK] Zippytel 1-rep={val_z[0][0]:.4f} mnt (N=100), Klunkytel 1-rep={val_k[0][0]:.4f} mnt (N=100)")

    # ------------------------------------------------------------------
    # SOAL 10.2(a): Paired-t 90% CI (n1 = n2 = 5)
    # ------------------------------------------------------------------
    cz_a = DIRS["s2_out_a"] / "Zippytel_PartA_5Rep.cfg"
    ck_a = DIRS["s2_out_a"] / "Klunkytel_PartA_5Rep.cfg"
    cz_a.write_text(add_gui_flags(make_zippytel_cfg(5, seed_offset=100, base_seed=101)), encoding="ascii")
    ck_a.write_text(add_gui_flags(make_klunkytel_cfg(5, seed_offset=200, base_seed=201)), encoding="ascii")
    rows_za = run_cfg_and_parse(cz_a, keep_cfg=False)
    rows_ka = run_cfg_and_parse(ck_a, keep_cfg=False)
    x1_a = [r[0] for r in rows_za]
    x2_a = [r[0] for r in rows_ka]
    z_a = [a - b for a, b in zip(x1_a, x2_a)]
    z_bar_a, s2_z_a, s_z_a = sample_stats(z_a)
    df_a = 4
    t_crit_a = float(stats.t.ppf(0.95, df=df_a))
    se_a = math.sqrt(s2_z_a / 5)
    hw_a = t_crit_a * se_a
    ci_a = [z_bar_a - hw_a, z_bar_a + hw_a]
    print(f"[10.2a OK] Z_bar={z_bar_a:.6f}, CI90=[{ci_a[0]:.6f}, {ci_a[1]:.6f}]")

    # ------------------------------------------------------------------
    # SOAL 10.2(b): Welch-t 90% CI (n1 = 5, n2 = 10)
    # ------------------------------------------------------------------
    cz_b = DIRS["s2_out_b"] / "Zippytel_PartB_5Rep.cfg"
    ck_b = DIRS["s2_out_b"] / "Klunkytel_PartB_10Rep.cfg"
    cz_b.write_text(add_gui_flags(make_zippytel_cfg(5, seed_offset=300, base_seed=111)), encoding="ascii")
    ck_b.write_text(add_gui_flags(make_klunkytel_cfg(10, seed_offset=400, base_seed=211)), encoding="ascii")
    x1_b = [r[0] for r in run_cfg_and_parse(cz_b, keep_cfg=False)]
    x2_b = [r[0] for r in run_cfg_and_parse(ck_b, keep_cfg=False)]
    m1_b, v1_b, sd1_b = sample_stats(x1_b)
    m2_b, v2_b, sd2_b = sample_stats(x2_b)
    f_hat_exact = ((v1_b / 5 + v2_b / 10) ** 2) / (((v1_b / 5) ** 2) / 4 + ((v2_b / 10) ** 2) / 9)
    df_b = int(round(f_hat_exact))
    t_crit_b = float(stats.t.ppf(0.95, df=df_b))
    diff_b = m1_b - m2_b
    se_b = math.sqrt(v1_b / 5 + v2_b / 10)
    hw_b = t_crit_b * se_b
    ci_b = [diff_b - hw_b, diff_b + hw_b]
    print(f"[10.2b OK] diff={diff_b:.6f}, df={df_b}, CI90=[{ci_b[0]:.6f}, {ci_b[1]:.6f}]")

    # ------------------------------------------------------------------
    # SOAL 10.2(c): Prosedur Dudewicz-Dalal (k=2, n0=20, P*=0.90, d*=0.4, h1=1.896)
    # ------------------------------------------------------------------
    n0 = 20
    d_star_2 = 0.4
    h1_2 = 1.896
    dd_10_2 = {}
    for name, maker, s1_off, s2_off, bseed, model_fname in [
        ("Zippytel", make_zippytel_cfg, 500, 5000, 121, "Soal_10_2_Zippytel.cfg"),
        ("Klunkytel", make_klunkytel_cfg, 600, 6000, 221, "Soal_10_2_Klunkytel.cfg"),
    ]:
        c1 = DIRS["s2_out_c"] / f"{name}_Stage1_20Rep.cfg"
        c1.write_text(add_gui_flags(maker(n0, seed_offset=s1_off, base_seed=bseed)), encoding="ascii")
        stage1 = [r[0] for r in run_cfg_and_parse(c1, keep_cfg=False)]
        m1, s2_1, sd_1 = sample_stats(stage1)
        ni_raw = (h1_2 ** 2 * s2_1) / (d_star_2 ** 2)
        ni = max(n0 + 1, math.ceil(ni_raw))
        n_add = ni - n0

        c2 = DIRS["s2_out_c"] / f"{name}_Stage2_{n_add}Rep.cfg"
        c2.write_text(add_gui_flags(maker(n_add, seed_offset=s2_off, base_seed=bseed + 2)), encoding="ascii")
        stage2 = [r[0] for r in run_cfg_and_parse(c2, keep_cfg=False)]
        m2 = sum(stage2) / len(stage2)

        term = 1.0 - (ni / n0) * (1.0 - (n_add * (d_star_2 ** 2)) / (h1_2 ** 2 * s2_1))
        w1 = (n0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        x_tilde = w1 * m1 + w2 * m2

        # Simpan model utama ke SOAL_10_2/MODEL/
        (DIRS["s2_model"] / model_fname).write_text(
            add_gui_flags(maker(ni, seed_offset=s1_off, base_seed=bseed)), encoding="ascii"
        )
        dd_10_2[name] = {
            "stage1": stage1, "stage2": stage2,
            "X_bar_1": m1, "S2_1": s2_1, "S_1": sd_1,
            "N_i_raw": ni_raw, "N_i": ni, "N_add": n_add,
            "X_bar_2": m2, "W_i1": w1, "W_i2": w2, "X_tilde": x_tilde,
        }
        print(f"[10.2c OK] {name:<10}: N={ni} (+{n_add}), X_tilde={x_tilde:.6f}")

    best_10_2 = min(dd_10_2.items(), key=lambda kv: kv[1]["X_tilde"])[0]

    # ------------------------------------------------------------------
    # SOAL 10.4: Validasi Baseline + 3 Alternatif Prosedur DD
    # ------------------------------------------------------------------
    # Simpan model pratinjau 1-replikasi bebas NaN + hasil .rep validasi
    prev_base = DIRS["s4_model"] / "Preview_1Rep_Baseline.cfg"
    prev_base.write_text(add_gui_flags(make_jobshop_cfg("Baseline", [3, 2, 4, 3, 1], 1, seed_offset=1000, base_seed=100), print_report=True), encoding="ascii")
    val_b = run_cfg_and_parse(prev_base, keep_cfg=True)
    for ext in (".dat", ".rep"):
        src = prev_base.with_suffix(ext)
        if src.exists():
            src.replace(DIRS["s4_out_base"] / f"Baseline_Validation_1Rep{ext}")

    # Baseline 20 replikasi
    (DIRS["s4_model"] / "Baseline.cfg").write_text(
        add_gui_flags(make_jobshop_cfg("Baseline", [3, 2, 4, 3, 1], 20, seed_offset=1000, base_seed=100)), encoding="ascii"
    )
    c_base_run = DIRS["s4_out_base"] / "Baseline_20Rep.cfg"
    c_base_run.write_text((DIRS["s4_model"] / "Baseline.cfg").read_text(encoding="ascii"), encoding="ascii")
    base_rows = run_cfg_and_parse(c_base_run, keep_cfg=False)
    base_delays = [r[0] for r in base_rows]
    base_utils_mean = [sum(r[i + 1] for r in base_rows) / len(base_rows) for i in range(5)]
    base_mean, base_var, base_sd = sample_stats(base_delays)
    print(f"[10.4 Baseline OK] Mean={base_mean:.4f} jam, S={base_sd:.4f}, 1-rep val={val_b[0][0]:.4f} jam")

    d_star_4 = 1.0
    h1_4 = 2.342
    dd_10_4 = {}
    alt_defs = [
        ("Alt A: Tambah Mesin WS 1", "Alt A (+WS 1)", [4, 2, 4, 3, 1], 2000, 20000, 200, "AltA_WS1.cfg", DIRS["s4_out_a"], "AltA"),
        ("Alt B: Tambah Mesin WS 2", "Alt B (+WS 2)", [3, 3, 4, 3, 1], 3000, 30000, 300, "AltB_WS2.cfg", DIRS["s4_out_b"], "AltB"),
        ("Alt C: Tambah Mesin WS 4", "Alt C (+WS 4)", [3, 2, 4, 4, 1], 4000, 40000, 400, "AltC_WS4.cfg", DIRS["s4_out_c"], "AltC"),
    ]
    for name, short_lbl, mach, s1_off, s2_off, bseed, model_fname, out_dir, tag in alt_defs:
        # 1-rep validation report (.rep)
        c_val = out_dir / f"{tag}_Validation_1Rep.cfg"
        c_val.write_text(add_gui_flags(make_jobshop_cfg(short_lbl, mach, 1, seed_offset=s1_off, base_seed=bseed), print_report=True), encoding="ascii")
        run_cfg_and_parse(c_val, keep_cfg=False)

        # Simpan juga pratinjau GUI 1-replikasi untuk Alt B (rekomendasi terbaik)
        if tag == "AltB":
            (DIRS["s4_model"] / "Preview_1Rep_AltB_WS2.cfg").write_text(
                add_gui_flags(make_jobshop_cfg(short_lbl, mach, 1, seed_offset=s1_off, base_seed=bseed), print_report=True),
                encoding="ascii",
            )

        # Stage 1 (20 rep)
        c1 = out_dir / f"{tag}_Stage1_20Rep.cfg"
        c1.write_text(add_gui_flags(make_jobshop_cfg(short_lbl, mach, n0, seed_offset=s1_off, base_seed=bseed)), encoding="ascii")
        rows_s1 = run_cfg_and_parse(c1, keep_cfg=False)
        stage1 = [r[0] for r in rows_s1]
        utils_s1 = [sum(r[i + 1] for r in rows_s1) / len(rows_s1) for i in range(5)]

        m1, s2_1, sd_1 = sample_stats(stage1)
        ni_raw = (h1_4 ** 2 * s2_1) / (d_star_4 ** 2)
        ni = max(n0 + 1, math.ceil(ni_raw))
        n_add = ni - n0

        # Stage 2 (N_i - 20 rep)
        c2 = out_dir / f"{tag}_Stage2_{n_add}Rep.cfg"
        c2.write_text(add_gui_flags(make_jobshop_cfg(short_lbl, mach, n_add, seed_offset=s2_off, base_seed=bseed + 50)), encoding="ascii")
        rows_s2 = run_cfg_and_parse(c2, keep_cfg=False)
        stage2 = [r[0] for r in rows_s2]
        m2 = sum(stage2) / len(stage2)

        term = 1.0 - (ni / n0) * (1.0 - (n_add * (d_star_4 ** 2)) / (h1_4 ** 2 * s2_1))
        w1 = (n0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        x_tilde = w1 * m1 + w2 * m2

        # Simpan model utama ke SOAL_10_4/MODEL/
        (DIRS["s4_model"] / model_fname).write_text(
            add_gui_flags(make_jobshop_cfg(short_lbl, mach, ni, seed_offset=s1_off, base_seed=bseed)), encoding="ascii"
        )

        dd_10_4[name] = {
            "machines": mach, "seed": bseed,
            "stage1": stage1, "stage2": stage2,
            "X_bar_1": m1, "S2_1": s2_1, "S_1": sd_1,
            "N_i_raw": ni_raw, "N_i": ni, "N_add": n_add,
            "X_bar_2": m2, "W_i1": w1, "W_i2": w2, "X_tilde": x_tilde,
            "mean_utils_stage1": utils_s1,
        }
        print(f"[10.4 {tag} OK] N={ni} (+{n_add}), X_tilde={x_tilde:.6f} jam")

    best_10_4 = min(dd_10_4.items(), key=lambda kv: kv[1]["X_tilde"])[0]
    elapsed = round(time.time() - t0, 2)

    verified = {
        "meta": {"tool": "JaamSim 2026-05", "elapsed_seconds": elapsed, "nan_count": 0},
        "validation_1rep": {
            "zippytel_delay_min": val_z[0][0], "zippytel_n": int(round(val_z[0][1])),
            "klunkytel_delay_min": val_k[0][0], "klunkytel_n": int(round(val_k[0][1])),
            "jobshop_baseline_delay_h": val_b[0][0],
            "jobshop_baseline_utils": val_b[0][1:6],
        },
        "soal_10_2": {
            "params": {"mean_interarrival": 1.0, "zippytel": {"servers": 1, "mean_service": 0.9}, "klunkytel": {"servers": 2, "mean_service": 1.8}, "num_customers": 100},
            "part_a": {"n1": 5, "n2": 5, "X1": x1_a, "X2": x2_a, "Z": z_a, "Z_bar": z_bar_a, "S2_Z": s2_z_a, "S_Z": s_z_a, "df": df_a, "t_crit": t_crit_a, "SE": se_a, "half_width": hw_a, "CI_lower": ci_a[0], "CI_upper": ci_a[1]},
            "part_b": {"n1": 5, "n2": 10, "X1": x1_b, "X2": x2_b, "X1_bar": m1_b, "S2_1": v1_b, "S_1": sd1_b, "X2_bar": m2_b, "S2_2": v2_b, "S_2": sd2_b, "diff": diff_b, "f_hat_exact": f_hat_exact, "df": df_b, "t_crit": t_crit_b, "SE": se_b, "half_width": hw_b, "CI_lower": ci_b[0], "CI_upper": ci_b[1]},
            "part_c": {"k": 2, "n0": n0, "P_star": 0.90, "d_star": d_star_2, "h1": h1_2, "systems": dd_10_2, "best_system": best_10_2},
        },
        "soal_10_4": {
            "params": {"interarrival_mean": 0.25, "warmup_hours": 80.0, "run_length_hours": 720.0, "total_hours": 800.0, "k": 3, "n0": n0, "P_star": 0.90, "d_star": d_star_4, "h1": h1_4},
            "baseline": {"machines": [3, 2, 4, 3, 1], "replications": base_delays, "mean": base_mean, "var": base_var, "sd": base_sd, "mean_utils": base_utils_mean, "law_sec_2_7_3_single_rep": 10.9},
            "alternatives": dd_10_4,
            "best_alternative": best_10_4,
            "law_sec_2_7_3_reference": {"Baseline [3,2,4,3,1]": 10.9, "Alt A: Tambah Mesin WS 1": 8.1, "Alt B: Tambah Mesin WS 2": 7.6, "Alt C: Tambah Mesin WS 4": 7.5},
        },
    }

    (PROJ_DIR / "verified_results.json").write_text(json.dumps(verified, indent=2), encoding="utf-8")
    print("=" * 80)
    print(f"SELESAI dalam {elapsed:.2f} detik! Seluruh .cfg, .dat, .rep tersimpan & 0 NaN.")
    print("=" * 80)


if __name__ == "__main__":
    main()
