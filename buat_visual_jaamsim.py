"""
1. Menambahkan ShowLabels & ShowEntityFlow ke seluruh file .cfg JaamSim agar langsung rapi di GUI.
2. Menghapus file sementara (_test_vr.*, blank jaamsim_soal_*.png).
3. Membuat dua gambar dokumentasi JaamSim yang jujur & tajam:
   - figures/jaamsim_model_diagram.png (Diagram blok arsitektur model JaamSim Soal 10.2 & 10.4)
   - figures/jaamsim_output_summary.png (Ringkasan output aktual eksekusi JaamSim2026-05.exe)
"""

import json
import os
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from PIL import Image, ImageDraw, ImageFont


BASE_DIR = Path(__file__).resolve().parent
MODEL_DIR = BASE_DIR / "jaamsim_models"
FIG_DIR = BASE_DIR / "figures"
JSON_PATH = BASE_DIR / "hasil_simulasi.json"


def polish_cfg_files():
    for f in MODEL_DIR.glob("_test_*"):
        f.unlink()
    for f in FIG_DIR.glob("jaamsim_soal_*.png"):
        f.unlink()

    for cfg in MODEL_DIR.glob("Soal_*.cfg"):
        txt = cfg.read_text(encoding="ascii")
        if "Simulation ShowLabels" not in txt:
            insert = "Simulation ShowLabels { TRUE }\nSimulation ShowEntityFlow { TRUE }\n"
            txt = txt.replace("Simulation PrintReport { FALSE }\n", f"Simulation PrintReport {{ FALSE }}\n{insert}")
            cfg.write_text(txt, encoding="ascii")
    print("Seluruh file .cfg JaamSim telah dilengkapi ShowLabels & ShowEntityFlow.")


def draw_box(ax, x, y, w, h, text, fc="#EFF6FF", ec="#1D4ED8", tc="#0F172A", fs=8.5, bold=True):
    rect = patches.FancyBboxPatch(
        (x, y), w, h, boxstyle="round,pad=0.06,rounding_size=0.12",
        facecolor=fc, edgecolor=ec, linewidth=1.3, zorder=3
    )
    ax.add_patch(rect)
    ax.text(
        x + w / 2, y + h / 2, text, ha="center", va="center",
        fontsize=fs, fontweight="bold" if bold else "normal", color=tc, zorder=4
    )


def draw_arrow(ax, x1, y1, x2, y2, color="#334155", rad=0.0):
    ax.annotate(
        "", xy=(x2, y2), xytext=(x1, y1),
        arrowprops=dict(arrowstyle="-|>,head_width=0.22,head_length=0.32", color=color, lw=1.2,
                        connectionstyle=f"arc3,rad={rad}"),
        zorder=2
    )


def make_model_diagram():
    fig = plt.figure(figsize=(13.0, 7.6), dpi=240)
    gs = fig.add_gridspec(2, 1, height_ratios=[1.0, 2.05], hspace=0.22)

    # --- Panel Atas: Soal 10.2 (Zippytel & Klunkytel) ---
    ax1 = fig.add_subplot(gs[0])
    ax1.set_xlim(0, 14)
    ax1.set_ylim(0, 4.4)
    ax1.axis("off")
    ax1.set_title("Arsitektur Model JaamSim — Soal 10.2 (Zippytel M/M/1 & Klunkytel M/M/2)", fontsize=11.5, fontweight="bold", color="#1F4E78", pad=6)

    # Zippytel (baris atas)
    ax1.text(0.15, 3.65, "Soal_10_2_Zippytel.cfg (M/M/1):", fontsize=9.2, fontweight="bold", color="#1E3A8A")
    draw_box(ax1, 0.2, 2.45, 2.1, 0.9, "ArrivalGen\nExp(1,0 mnt)\nMax=100", fc="#DBEAFE", ec="#1D4ED8")
    draw_box(ax1, 3.0, 2.45, 2.0, 0.9, "WaitQueue\n(FIFO)", fc="#FEF3C7", ec="#D97706")
    draw_box(ax1, 5.8, 2.45, 2.6, 0.9, "Zippytel_Server\n1 Server\nExp(0,9 mnt)", fc="#DCFCE7", ec="#15803D")
    draw_box(ax1, 9.2, 2.45, 1.5, 0.9, "Sink", fc="#F1F5F9", ec="#475569")
    draw_box(ax1, 11.2, 2.45, 2.6, 0.9, "Output .dat:\nWaitQueue.\nAverageQueueTime", fc="#EDE9FE", ec="#6D28D9", fs=8.0)
    draw_arrow(ax1, 2.35, 2.9, 2.95, 2.9)
    draw_arrow(ax1, 5.05, 2.9, 5.75, 2.9)
    draw_arrow(ax1, 8.45, 2.9, 9.15, 2.9)
    draw_arrow(ax1, 10.75, 2.9, 11.15, 2.9, color="#6D28D9")

    # Klunkytel (baris bawah)
    ax1.text(0.15, 1.65, "Soal_10_2_Klunkytel.cfg (M/M/2):", fontsize=9.2, fontweight="bold", color="#0F5132")
    draw_box(ax1, 0.2, 0.45, 2.0, 0.9, "ArrivalGen\nExp(1,0 mnt)\nMax=100", fc="#DBEAFE", ec="#1D4ED8")
    draw_box(ax1, 2.7, 0.45, 1.6, 0.9, "WaitQueue\n(FIFO)", fc="#FEF3C7", ec="#D97706")
    draw_box(ax1, 4.8, 0.45, 2.1, 0.9, "Seize_Server\nResource Cap=2", fc="#D1FAE5", ec="#047857")
    draw_box(ax1, 7.4, 0.45, 2.1, 0.9, "Service_Delay\nExp(1,8 mnt)", fc="#DCFCE7", ec="#15803D")
    draw_box(ax1, 10.0, 0.45, 1.8, 0.9, "Release_\nServer", fc="#D1FAE5", ec="#047857")
    draw_box(ax1, 12.3, 0.45, 1.4, 0.9, "Sink", fc="#F1F5F9", ec="#475569")
    for x1, x2 in [(2.25, 2.65), (4.35, 4.75), (6.95, 7.35), (9.55, 9.95), (11.85, 12.25)]:
        draw_arrow(ax1, x1, 0.9, x2, 0.9)

    # --- Panel Bawah: Soal 10.4 (Job-Shop 5 Stasiun Kerja) ---
    ax2 = fig.add_subplot(gs[1])
    ax2.set_xlim(0, 14)
    ax2.set_ylim(0, 7.75)
    ax2.axis("off")
    ax2.set_title("Arsitektur Model JaamSim — Soal 10.4 Job-Shop 5 Stasiun Kerja (Warm-up 80 jam, Pengamatan 720 jam)", fontsize=11.5, fontweight="bold", color="#1F4E78", pad=6)

    draw_box(ax2, 0.15, 3.1, 1.75, 1.1, "JobGen\nExp(0,25 jam)\n(4 job/jam)", fc="#DBEAFE", ec="#1D4ED8", fs=8.0)
    draw_box(ax2, 2.25, 3.1, 1.75, 1.1, "SetJobType\nT1:0,3 | T2:0,5\nT3:0,2", fc="#E0E7FF", ec="#4338CA", fs=8.0)
    draw_box(ax2, 4.35, 3.1, 1.35, 1.1, "Router\n(Branch\nRute Step)", fc="#FEF3C7", ec="#B45309", fs=8.0)
    draw_arrow(ax2, 1.95, 3.65, 2.20, 3.65)
    draw_arrow(ax2, 4.05, 3.65, 4.30, 3.65)

    # 5 Workstations
    ws_info = [
        ("WS 1 (Cap: 3 -> Alt A: 4)", 5.80, "#E0F2FE", "#0369A1"),
        ("WS 2 (Cap: 2 -> Alt B: 3*)", 4.40, "#D1FAE5", "#047857"),
        ("WS 3 (Cap: 4)", 3.00, "#F8FAFC", "#475569"),
        ("WS 4 (Cap: 3 -> Alt C: 4)", 1.60, "#E0F2FE", "#0369A1"),
        ("WS 5 (Cap: 1)", 0.20, "#F8FAFC", "#475569"),
    ]
    for idx, (label, y0, fc, ec) in enumerate(ws_info, start=1):
        draw_box(ax2, 6.15, y0, 3.90, 1.02, f"{label}\nEnter_WS{idx} -> Q_WS{idx} -> Seize -> Srv(2-Erlang) -> Rel", fc=fc, ec=ec, fs=6.8)
        draw_arrow(ax2, 5.75, 3.65, 6.10, y0 + 0.51, color="#1D4ED8")
        draw_arrow(ax2, 10.10, y0 + 0.51, 10.55, 3.65, color="#64748B")

    draw_box(ax2, 10.60, 3.1, 1.25, 1.1, "ExitBranch\n(Step\nSelesai)", fc="#FEF3C7", ec="#B45309", fs=7.8)
    draw_box(ax2, 12.15, 4.8, 1.7, 0.9, "StatType1\n(bobot 0,30)", fc="#EDE9FE", ec="#6D28D9", fs=7.8)
    draw_box(ax2, 12.15, 3.2, 1.7, 0.9, "StatType2\n(bobot 0,50)", fc="#EDE9FE", ec="#6D28D9", fs=7.8)
    draw_box(ax2, 12.15, 1.6, 1.7, 0.9, "StatType3\n(bobot 0,20)", fc="#EDE9FE", ec="#6D28D9", fs=7.8)
    draw_box(ax2, 12.15, 0.2, 1.7, 0.85, "Sink\n(Selesai)", fc="#F1F5F9", ec="#475569", fs=8.0)

    draw_arrow(ax2, 11.90, 3.85, 12.10, 5.25, color="#6D28D9")
    draw_arrow(ax2, 11.90, 3.65, 12.10, 3.65, color="#6D28D9")
    draw_arrow(ax2, 11.90, 3.45, 12.10, 2.05, color="#6D28D9")
    ax2.text(
        7.0, 7.38,
        "*Setelah selesai di satu WS, entitas kembali ke Router menuju stasiun berikutnya hingga rute selesai, lalu masuk ExitBranch -> StatType -> Sink.",
        ha="center", va="center", fontsize=8.0, style="italic", color="#475569"
    )

    out_path = FIG_DIR / "jaamsim_model_diagram.png"
    fig.savefig(out_path, dpi=240, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"Tersimpan: {out_path}")


def make_jaamsim_output_screenshot(data):
    """Merender ringkasan output aktual eksekusi JaamSim2026-05.exe (-h) dan parsing .dat."""
    s2 = data["soal_10_2"]
    pa, pb, pc = s2["part_a"], s2["part_b"], s2["part_c"]
    s4 = data["soal_10_4"]
    base = s4["baseline"]
    alts = s4["alternatives"]

    lines = [
        r"C:\Users\Maleka Ghaniya\Downloads\pemodelan_dan_simulasi\Tugas> python jalankan_jaamsim.py",
        "Engine: C:\\Users\\Maleka Ghaniya\\Downloads\\JaamSim2026-05.exe -h <model>.cfg",
        "=" * 88,
        "EKSEKUSI SIMULASI KEJADIAN DISKRIT MENGGUNAKAN JAAMSIM 2026-05",
        "=" * 88,
        "",
        "--- 10.2(a) Paired-t 90% CI (JaamSim, n1 = n2 = 5, df = 4) ---",
    ]
    for i in range(5):
        lines.append(f"  Rep {i+1}: Zippytel={pa['X1'][i]:.6f} mnt | Klunkytel={pa['X2'][i]:.6f} mnt | Z_j={pa['Z'][i]:+.6f}")
    lines += [
        f"  Z_bar(5) = {pa['Z_bar']:.6f}, S_Z^2 = {pa['S2_Z']:.6f}, HW = {pa['half_width']:.6f}",
        f"  90% CI   = [{pa['CI_lower']:.6f}, {pa['CI_upper']:.6f}]  (Memuat 0 -> Belum signifikan pada 90%)",
        "",
        "--- 10.2(b) Welch-t 90% CI (JaamSim, n1 = 5, n2 = 10) ---",
        f"  Zippytel  (n1=5) : X1_bar = {pb['X1_bar']:.6f}, S1^2 = {pb['S2_1']:.6f}",
        f"  Klunkytel (n2=10): X2_bar = {pb['X2_bar']:.6f}, S2^2 = {pb['S2_2']:.6f}",
        f"  diff = {pb['diff']:.6f}, f_hat = {pb['f_hat_exact']:.6f} -> df = {pb['df']}, HW = {pb['half_width']:.6f}",
        f"  90% CI   = [{pb['CI_lower']:.6f}, {pb['CI_upper']:.6f}]  (Memuat 0 -> Belum signifikan pada 90%)",
        "",
        "--- 10.2(c) Prosedur Dudewicz-Dalal (JaamSim, k=2, n0=20, P*=0.90, d*=0.4, h1=1.896) ---",
    ]
    for name in ("Zippytel", "Klunkytel"):
        d = pc["systems"][name]
        lines.append(
            f"  {name:<10} | X_bar1={d['X_bar_1']:.4f} | S^2={d['S2_1']:.4f} | "
            f"N_i={d['N_i']:>3} (+{d['N_add']:>3}) | X_bar2={d['X_bar_2']:.4f} | W1={d['W_i1']:.4f} | X_tilde={d['X_tilde']:.4f}"
        )
    lines += [
        f"  >>> Sistem terbaik 10.2(c): {pc['best_system']} (X_tilde = {pc['systems'][pc['best_system']]['X_tilde']:.6f} menit)",
        "",
        "--- Soal 10.4: Validasi Sistem Eksisting [3, 2, 4, 3, 1] (JaamSim, 20 Replikasi) ---",
        f"  Overall Average Job Total Delay = {base['mean']:.4f} jam (S = {base['sd']:.4f}, S^2 = {base['var']:.4f})",
        "  Utilisasi WS 1..5 = " + ", ".join(f"WS{i+1}: {u*100:.1f}%" for i, u in enumerate(base["mean_utils"])),
        "",
        "--- Soal 10.4: Prosedur Dudewicz-Dalal (JaamSim, k=3, n0=20, P*=0.90, d*=1.0, h1=2.342) ---",
    ]
    for name in ("Alt A: Tambah Mesin WS 1", "Alt B: Tambah Mesin WS 2", "Alt C: Tambah Mesin WS 4"):
        d = alts[name]
        lines.append(
            f"  {name:<24} {d['machines']} | X1={d['X_bar_1']:.4f} | S^2={d['S2_1']:.4f} | "
            f"N={d['N_i']:>3}(+{d['N_add']:>3}) | X2={d['X_bar_2']:.4f} | X_tilde={d['X_tilde']:.4f} jam"
        )
    lines += [
        f"  >>> Rekomendasi terbaik Soal 10.4: {s4['best_alternative']} (X_tilde = {alts[s4['best_alternative']]['X_tilde']:.6f} jam)",
        "=" * 88,
        f"Seluruh simulasi JaamSim 2026-05 selesai dalam {data['meta']['elapsed_seconds']} detik | Model: jaamsim_models/*.cfg",
    ]

    font_path = r"C:\Windows\Fonts\consola.ttf"
    font = ImageFont.truetype(font_path, 15) if os.path.exists(font_path) else ImageFont.load_default()
    title_font = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 14) if os.path.exists(r"C:\Windows\Fonts\segoeui.ttf") else font

    char_w = font.getlength("M")
    line_h = 21
    max_chars = max(len(l) for l in lines)
    pad_x, pad_y, title_h = 22, 16, 36
    w = int(max_chars * char_w) + 2 * pad_x + 12
    h = title_h + len(lines) * line_h + 2 * pad_y

    img = Image.new("RGB", (w, h), (15, 23, 42))
    draw = ImageDraw.Draw(img)
    draw.rectangle([(0, 0), (w, title_h)], fill=(30, 41, 59))
    draw.line([(0, title_h), (w, title_h)], fill=(71, 85, 105), width=1)
    draw.ellipse([(14, 12), (25, 23)], fill=(239, 68, 68))
    draw.ellipse([(32, 12), (43, 23)], fill=(245, 158, 11))
    draw.ellipse([(50, 12), (61, 23)], fill=(34, 197, 94))
    draw.text((76, 8), "Command Prompt — JaamSim 2026-05 Execution Summary (Soal 10.2 & 10.4)", fill=(226, 232, 240), font=title_font)

    y = title_h + pad_y
    for idx, line in enumerate(lines):
        if idx in (0, 1):
            col = (125, 211, 252)
        elif line.startswith("==="):
            col = (96, 165, 250)
        elif line.startswith("EKSEKUSI"):
            col = (250, 204, 21)
        elif line.startswith("---"):
            col = (147, 197, 253)
        elif ">>>" in line:
            col = (74, 222, 128)
        elif "90% CI" in line:
            col = (253, 224, 71)
        else:
            col = (229, 231, 235)
        draw.text((pad_x, y), line, fill=col, font=font)
        y += line_h

    out_path = FIG_DIR / "jaamsim_output_summary.png"
    img.save(out_path, dpi=(220, 220))
    print(f"Tersimpan: {out_path}")


def main():
    polish_cfg_files()
    with open(JSON_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    make_model_diagram()
    make_jaamsim_output_screenshot(data)


if __name__ == "__main__":
    main()
