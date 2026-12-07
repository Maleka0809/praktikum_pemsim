"""
Simulasi Kejadian Diskrit (Discrete-Event Simulation) menggunakan SimPy
untuk Soal 10.2 dan Soal 10.4
Buku: Averill M. Law, Simulation Modeling and Analysis (5th Ed., hal. 603-604)

Menghasilkan:
- Output teks ringkasan statistik di terminal
- File JSON (hasil_simulasi.json) berisi seluruh data replikasi dan hasil statistik
  untuk diimpor ke Excel dan laporan LaTeX.
"""

import json
import math
import os
import random
import time
import simpy
from scipy import stats


# ==============================================================================
# FUNGSI BANTU STATISTIK
# ==============================================================================

def sample_stats(data):
    """Menghitung rata-rata sampel, variansi sampel (S^2), dan std deviasi (S)."""
    n = len(data)
    mean = sum(data) / n
    var = sum((x - mean) ** 2 for x in data) / (n - 1) if n > 1 else 0.0
    sd = math.sqrt(var)
    return mean, var, sd


def erlang2(mean, rng):
    """Membangkitkan bilangan acak berdistribusi 2-Erlang dengan rata-rata `mean`."""
    rate = 2.0 / mean
    return rng.expovariate(rate) + rng.expovariate(rate)


# ==============================================================================
# SOAL 10.2: MODEL SIMPY M/M/s (ZIPPYTEL vs. KLUNKYTEL)
# ==============================================================================

def simulate_mms_simpy(mean_interarrival, mean_service, num_servers, num_customers, rng):
    """
    Simulasi sistem antrean M/M/s menggunakan SimPy (FIFO, kondisi awal kosong & idle).
    Mengembalikan rata-rata delay dalam antrean untuk `num_customers` pelanggan pertama.
    """
    env = simpy.Environment()
    servers = simpy.Resource(env, capacity=num_servers)
    delays = []

    def customer_process(env, arrival_time):
        with servers.request() as req:
            yield req
            delay = env.now - arrival_time
            delays.append(delay)
            service_time = rng.expovariate(1.0 / mean_service)
            yield env.timeout(service_time)

    def arrival_generator(env):
        for _ in range(num_customers):
            interarrival = rng.expovariate(1.0 / mean_interarrival)
            yield env.timeout(interarrival)
            env.process(customer_process(env, env.now))

    env.process(arrival_generator(env))
    env.run()

    return sum(delays) / len(delays)


def run_soal_10_2():
    """Menjalankan seluruh eksperimen Soal 10.2 (a), (b), dan (c)."""
    print("=" * 78)
    print("SOAL 10.2: PERBANDINGAN DUA SISTEM (ZIPPYTEL vs. KLUNKYTEL) - SIMPY")
    print("=" * 78)

    # Parameter sistem (Law Example 10.1)
    mean_arr = 1.0
    mean_srv_z, srv_z = 0.9, 1    # Zippytel: M/M/1, mean service = 0.9 menit
    mean_srv_k, srv_k = 1.8, 2    # Klunkytel: M/M/2, mean service = 1.8 menit/server
    n_cust = 100

    # RNG independen untuk setiap sistem dan sub-bagian
    rng_z_a = random.Random(10201)
    rng_k_a = random.Random(10202)

    # ------------------------------------------------------------------
    # Bagian (a): Paired-t 90% CI (n1 = n2 = 5, simulasi independen)
    # ------------------------------------------------------------------
    x1_a = [simulate_mms_simpy(mean_arr, mean_srv_z, srv_z, n_cust, rng_z_a) for _ in range(5)]
    x2_a = [simulate_mms_simpy(mean_arr, mean_srv_k, srv_k, n_cust, rng_k_a) for _ in range(5)]
    z_a = [a - b for a, b in zip(x1_a, x2_a)]

    z_bar_a, s2_z_a, s_z_a = sample_stats(z_a)
    df_a = 5 - 1
    t_crit_a = float(stats.t.ppf(0.95, df=df_a))
    se_a = math.sqrt(s2_z_a / 5)
    hw_a = t_crit_a * se_a
    ci_a = [z_bar_a - hw_a, z_bar_a + hw_a]

    print("\n--- 10.2(a) Paired-t 90% Confidence Interval (n1 = n2 = 5) ---")
    print(f"{'Rep':>4} | {'X_1j (Zippytel)':>16} | {'X_2j (Klunkytel)':>16} | {'Z_j = X1 - X2':>14}")
    print("-" * 60)
    for i in range(5):
        print(f"{i+1:>4} | {x1_a[i]:>16.6f} | {x2_a[i]:>16.6f} | {z_a[i]:>14.6f}")
    print("-" * 60)
    print(f"Z_bar(5)    = {z_bar_a:.6f} menit")
    print(f"S_Z^2(5)    = {s2_z_a:.6f},  S_Z(5) = {s_z_a:.6f}")
    print(f"df          = {df_a},  t_(4, 0.95) = {t_crit_a:.6f}")
    print(f"Half-width  = {hw_a:.6f}")
    print(f"90% CI      = [{ci_a[0]:.6f}, {ci_a[1]:.6f}]")
    print(f"Memuat 0?   = {'Ya (belum signifikan pada 90%)' if ci_a[0] <= 0 <= ci_a[1] else 'Tidak (signifikan pada 90%)'}")

    # ------------------------------------------------------------------
    # Bagian (b): Welch-t 90% CI (n1 = 5, n2 = 10, simulasi independen)
    # ------------------------------------------------------------------
    rng_z_b = random.Random(10211)
    rng_k_b = random.Random(10212)

    x1_b = [simulate_mms_simpy(mean_arr, mean_srv_z, srv_z, n_cust, rng_z_b) for _ in range(5)]
    x2_b = [simulate_mms_simpy(mean_arr, mean_srv_k, srv_k, n_cust, rng_k_b) for _ in range(10)]

    m1_b, v1_b, sd1_b = sample_stats(x1_b)
    m2_b, v2_b, sd2_b = sample_stats(x2_b)
    f_hat_exact = ((v1_b / 5 + v2_b / 10) ** 2) / (
        ((v1_b / 5) ** 2) / 4 + ((v2_b / 10) ** 2) / 9
    )
    df_b = int(round(f_hat_exact))
    t_crit_b = float(stats.t.ppf(0.95, df=df_b))
    diff_b = m1_b - m2_b
    se_b = math.sqrt(v1_b / 5 + v2_b / 10)
    hw_b = t_crit_b * se_b
    ci_b = [diff_b - hw_b, diff_b + hw_b]

    print("\n--- 10.2(b) Welch-t 90% Confidence Interval (n1 = 5, n2 = 10) ---")
    print(f"Zippytel  (n1=5) : X_bar_1 = {m1_b:.6f}, S_1^2 = {v1_b:.6f}, S_1 = {sd1_b:.6f}")
    print(f"Klunkytel (n2=10): X_bar_2 = {m2_b:.6f}, S_2^2 = {v2_b:.6f}, S_2 = {sd2_b:.6f}")
    print(f"X_bar_1 - X_bar_2 = {diff_b:.6f} menit")
    print(f"f_hat (eksak)     = {f_hat_exact:.6f} -> dibulatkan df = {df_b}")
    print(f"t_(df, 0.95)      = {t_crit_b:.6f},  SE = {se_b:.6f},  Half-width = {hw_b:.6f}")
    print(f"90% CI            = [{ci_b[0]:.6f}, {ci_b[1]:.6f}]")
    print(f"Memuat 0?         = {'Ya (belum signifikan pada 90%)' if ci_b[0] <= 0 <= ci_b[1] else 'Tidak (signifikan pada 90%)'}")

    # ------------------------------------------------------------------
    # Bagian (c): Prosedur Dudewicz-Dalal (DD) (k=2, n0=20, P*=0.90, d*=0.4)
    # ------------------------------------------------------------------
    n0 = 20
    d_star = 0.4
    h1 = 1.896  # Law Table 10.4 / Table 10.11 Appendix 10B (k=2, P*=0.90, n0=20)

    rng_z_c = random.Random(10221)
    rng_k_c = random.Random(10222)

    dd_configs = [
        ("Zippytel", mean_srv_z, srv_z, rng_z_c),
        ("Klunkytel", mean_srv_k, srv_k, rng_k_c),
    ]

    dd_results = {}
    print("\n--- 10.2(c) Prosedur Dudewicz-Dalal (k=2, n0=20, P*=0.90, d*=0.4, h1=1.896) ---")
    for name, ms, ns, r in dd_configs:
        stage1 = [simulate_mms_simpy(mean_arr, ms, ns, n_cust, r) for _ in range(n0)]
        m1, s2_1, sd_1 = sample_stats(stage1)
        ni_raw = (h1 ** 2 * s2_1) / (d_star ** 2)
        ni = max(n0 + 1, math.ceil(ni_raw))
        n_add = ni - n0
        stage2 = [simulate_mms_simpy(mean_arr, ms, ns, n_cust, r) for _ in range(n_add)]
        m2 = sum(stage2) / len(stage2)
        term = 1.0 - (ni / n0) * (1.0 - (n_add * (d_star ** 2)) / (h1 ** 2 * s2_1))
        w1 = (n0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        x_tilde = w1 * m1 + w2 * m2

        dd_results[name] = {
            "stage1": stage1,
            "stage2": stage2,
            "X_bar_1": m1,
            "S2_1": s2_1,
            "S_1": sd_1,
            "N_i_raw": ni_raw,
            "N_i": ni,
            "N_add": n_add,
            "X_bar_2": m2,
            "W_i1": w1,
            "W_i2": w2,
            "X_tilde": x_tilde,
        }
        print(
            f"{name:<10} | X_bar1={m1:.4f} | S^2={s2_1:.4f} | N_i={ni:>4} "
            f"(+{n_add:>3}) | X_bar2={m2:.4f} | W1={w1:.4f}, W2={w2:.4f} | X_tilde={x_tilde:.4f}"
        )

    best_10_2 = min(dd_results.items(), key=lambda kv: kv[1]["X_tilde"])[0]
    print(f">>> Sistem terbaik 10.2(c): {best_10_2} (X_tilde = {dd_results[best_10_2]['X_tilde']:.6f} menit)")

    return {
        "params": {
            "mean_interarrival": mean_arr,
            "zippytel": {"servers": srv_z, "mean_service": mean_srv_z},
            "klunkytel": {"servers": srv_k, "mean_service": mean_srv_k},
            "num_customers": n_cust,
            "seeds": {"a_z": 10201, "a_k": 10202, "b_z": 10211, "b_k": 10212, "c_z": 10221, "c_k": 10222},
        },
        "part_a": {
            "n1": 5, "n2": 5,
            "X1": x1_a, "X2": x2_a, "Z": z_a,
            "Z_bar": z_bar_a, "S2_Z": s2_z_a, "S_Z": s_z_a,
            "df": df_a, "t_crit": t_crit_a, "SE": se_a, "half_width": hw_a,
            "CI_lower": ci_a[0], "CI_upper": ci_a[1],
        },
        "part_b": {
            "n1": 5, "n2": 10,
            "X1": x1_b, "X2": x2_b,
            "X1_bar": m1_b, "S2_1": v1_b, "S_1": sd1_b,
            "X2_bar": m2_b, "S2_2": v2_b, "S_2": sd2_b,
            "diff": diff_b, "f_hat_exact": f_hat_exact, "df": df_b,
            "t_crit": t_crit_b, "SE": se_b, "half_width": hw_b,
            "CI_lower": ci_b[0], "CI_upper": ci_b[1],
        },
        "part_c": {
            "k": 2, "n0": n0, "P_star": 0.90, "d_star": d_star, "h1": h1,
            "systems": dd_results,
            "best_system": best_10_2,
        },
    }


# ==============================================================================
# SOAL 10.4: MODEL SIMPY JOB-SHOP (LAW SEC. 2.7) + PROSEDUR DD
# ==============================================================================

# Rute tiap tipe job: daftar (indeks_stasiun_0based, mean_service_erlang2_jam)
ROUTES = {
    1: [(2, 0.50), (0, 0.60), (1, 0.85), (4, 0.50)],            # WS 3 -> 1 -> 2 -> 5
    2: [(3, 1.10), (0, 0.80), (2, 0.75)],                       # WS 4 -> 1 -> 3
    3: [(1, 1.20), (4, 0.25), (0, 0.70), (3, 0.90), (2, 1.00)], # WS 2 -> 5 -> 1 -> 4 -> 3
}
JOB_PROBS = {1: 0.30, 2: 0.50, 3: 0.20}


def choose_job_type(rng):
    u = rng.random()
    if u < 0.30:
        return 1
    elif u < 0.80:
        return 2
    return 3


def simulate_job_shop_simpy(machines, rng, warmup=80.0, run_length=720.0):
    """
    Simulasi Model Job-Shop (Law Sec. 2.7) menggunakan SimPy.
    - 5 stasiun kerja (simpy.Resource FIFO) dengan kapasitas `machines`.
    - Kedatangan eksponensial mean 0.25 jam.
    - Waktu layanan 2-Erlang sesuai rute tipe job.
    - Warm-up: 10 hari kerja (80 jam), pengumpulan data: 90 hari kerja (720 jam).
    Mengembalikan:
      overall_avg_delay = 0.3 * avg_delay_type1 + 0.5 * avg_delay_type2 + 0.2 * avg_delay_type3
    sesuai definisi Law Sec. 2.7.
    """
    end_time = warmup + run_length
    env = simpy.Environment()
    stations = [simpy.Resource(env, capacity=m) for m in machines]

    delay_sum = {1: 0.0, 2: 0.0, 3: 0.0}
    job_count = {1: 0, 2: 0, 3: 0}

    # Untuk validasi utilisasi stasiun selama periode pengamatan [warmup, end_time]
    busy_time = [0.0] * 5

    def job_process(env, jtype):
        total_delay = 0.0
        for st_idx, mean_srv in ROUTES[jtype]:
            arr_q = env.now
            with stations[st_idx].request() as req:
                yield req
                start_srv = env.now
                total_delay += (start_srv - arr_q)
                srv_time = erlang2(mean_srv, rng)
                yield env.timeout(srv_time)
                end_srv = env.now
                # Catat waktu sibuk yang jatuh di dalam periode pengamatan [warmup, end_time]
                if end_srv > warmup and start_srv < end_time:
                    overlap_start = max(start_srv, warmup)
                    overlap_end = min(end_srv, end_time)
                    if overlap_end > overlap_start:
                        busy_time[st_idx] += (overlap_end - overlap_start)

        # Catat total delay job yang selesai pada periode pengamatan [warmup, end_time]
        if warmup <= env.now <= end_time:
            delay_sum[jtype] += total_delay
            job_count[jtype] += 1

    def arrival_generator(env):
        while True:
            interarr = rng.expovariate(1.0 / 0.25)
            yield env.timeout(interarr)
            if env.now > end_time:
                break
            jtype = choose_job_type(rng)
            env.process(job_process(env, jtype))

    env.process(arrival_generator(env))
    env.run(until=end_time)

    # Hitung overall average job total delay (berbobot probabilitas tipe job Law Sec. 2.7)
    type_avgs = {}
    for jt in (1, 2, 3):
        type_avgs[jt] = delay_sum[jt] / job_count[jt] if job_count[jt] > 0 else 0.0
    overall_avg = sum(JOB_PROBS[jt] * type_avgs[jt] for jt in (1, 2, 3))

    utils = [busy_time[i] / (machines[i] * run_length) for i in range(5)]
    return overall_avg, utils


def run_soal_10_4():
    """Menjalankan validasi baseline dan Prosedur DD untuk Soal 10.4."""
    print("\n" + "=" * 78)
    print("SOAL 10.4: MODEL JOB-SHOP (LAW SEC. 2.7) + PROSEDUR DUDEWICZ-DALAL - SIMPY")
    print("=" * 78)

    # ------------------------------------------------------------------
    # Validasi Sistem Eksisting (3, 2, 4, 3, 1) - 20 replikasi referensi
    # ------------------------------------------------------------------
    rng_base = random.Random(10400)
    base_delays = []
    base_utils_accum = [0.0] * 5
    for _ in range(20):
        d, u = simulate_job_shop_simpy([3, 2, 4, 3, 1], rng_base)
        base_delays.append(d)
        for idx in range(5):
            base_utils_accum[idx] += u[idx]
    base_mean, base_var, base_sd = sample_stats(base_delays)
    base_utils_mean = [x / 20.0 for x in base_utils_accum]

    print("\n--- Validasi Sistem Eksisting [3, 2, 4, 3, 1] (20 Replikasi) ---")
    print(f"Rata-rata Overall Job Total Delay = {base_mean:.4f} jam (S = {base_sd:.4f}, S^2 = {base_var:.4f})")
    print("Rata-rata Utilisasi WS 1..5       =", ", ".join(f"WS{i+1}: {u:.3f}" for i, u in enumerate(base_utils_mean)))
    print("(Referensi Law Sec. 2.7.3 satu replikasi: 10.9 jam; bottleneck di WS 1, 2, 4)")

    # ------------------------------------------------------------------
    # Prosedur DD untuk k = 3 alternatif: Tambah 1 mesin di WS 1, 2, atau 4
    # ------------------------------------------------------------------
    n0 = 20
    d_star = 1.0
    h1 = 2.342  # Law Table 10.4 / Table 10.11 Appendix 10B (k=3, P*=0.90, n0=20)

    configs = [
        ("Alt A: Tambah Mesin WS 1", [4, 2, 4, 3, 1], 10401),
        ("Alt B: Tambah Mesin WS 2", [3, 3, 4, 3, 1], 10402),
        ("Alt C: Tambah Mesin WS 4", [3, 2, 4, 4, 1], 10403),
    ]

    dd_results = {}
    print("\n--- 10.4 Prosedur Dudewicz-Dalal (k=3, n0=20, P*=0.90, d*=1.0 jam, h1=2.342) ---")
    for name, mach, seed in configs:
        r = random.Random(seed)
        stage1 = []
        utils_s1 = [0.0] * 5
        for _ in range(n0):
            d, u = simulate_job_shop_simpy(mach, r)
            stage1.append(d)
            for idx in range(5):
                utils_s1[idx] += u[idx]
        m1, s2_1, sd_1 = sample_stats(stage1)
        ni_raw = (h1 ** 2 * s2_1) / (d_star ** 2)
        ni = max(n0 + 1, math.ceil(ni_raw))
        n_add = ni - n0

        stage2 = []
        for _ in range(n_add):
            d, _ = simulate_job_shop_simpy(mach, r)
            stage2.append(d)
        m2 = sum(stage2) / len(stage2)

        term = 1.0 - (ni / n0) * (1.0 - (n_add * (d_star ** 2)) / (h1 ** 2 * s2_1))
        w1 = (n0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        x_tilde = w1 * m1 + w2 * m2

        dd_results[name] = {
            "machines": mach,
            "seed": seed,
            "stage1": stage1,
            "stage2": stage2,
            "X_bar_1": m1,
            "S2_1": s2_1,
            "S_1": sd_1,
            "N_i_raw": ni_raw,
            "N_i": ni,
            "N_add": n_add,
            "X_bar_2": m2,
            "W_i1": w1,
            "W_i2": w2,
            "X_tilde": x_tilde,
            "mean_utils_stage1": [x / n0 for x in utils_s1],
        }
        print(
            f"{name:<25} {mach} | X_bar1={m1:.4f} | S^2={s2_1:.4f} | "
            f"N_i={ni:>4} (+{n_add:>3}) | X_bar2={m2:.4f} | W1={w1:.4f} | X_tilde={x_tilde:.4f} jam"
        )

    best_10_4 = min(dd_results.items(), key=lambda kv: kv[1]["X_tilde"])[0]
    print(f">>> Rekomendasi terbaik Soal 10.4: {best_10_4} (X_tilde = {dd_results[best_10_4]['X_tilde']:.6f} jam)")

    return {
        "params": {
            "interarrival_mean": 0.25,
            "warmup_hours": 80.0,
            "run_length_hours": 720.0,
            "total_hours": 800.0,
            "k": 3, "n0": n0, "P_star": 0.90, "d_star": d_star, "h1": h1,
        },
        "baseline": {
            "machines": [3, 2, 4, 3, 1],
            "seed": 10400,
            "replications": base_delays,
            "mean": base_mean,
            "var": base_var,
            "sd": base_sd,
            "mean_utils": base_utils_mean,
            "law_sec_2_7_3_single_rep": 10.9,
        },
        "alternatives": dd_results,
        "best_alternative": best_10_4,
        "law_sec_2_7_3_reference": {
            "Baseline [3,2,4,3,1]": 10.9,
            "Alt A: Tambah Mesin WS 1": 8.1,
            "Alt B: Tambah Mesin WS 2": 7.6,
            "Alt C: Tambah Mesin WS 4": 7.5,
        },
    }


def main():
    t0 = time.time()
    res_10_2 = run_soal_10_2()
    res_10_4 = run_soal_10_4()
    elapsed = time.time() - t0

    output = {
        "meta": {
            "tool": "Python + SimPy",
            "simpy_version": simpy.__version__,
            "elapsed_seconds": round(elapsed, 2),
        },
        "soal_10_2": res_10_2,
        "soal_10_4": res_10_4,
    }

    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "hasil_simulasi.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(output, f, indent=2)

    print("\n" + "=" * 78)
    print(f"Simulasi selesai dalam {elapsed:.2f} detik. Data disimpan ke: {out_path}")
    print("=" * 78)


if __name__ == "__main__":
    main()
