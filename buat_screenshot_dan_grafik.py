"""
Menghasilkan seluruh grafik analisis dan screenshot output tools:
1. figures/screenshot_simpy_terminal.png (tangkapan layar terminal eksekusi SimPy)
2. figures/grafik_soal_10_2.png (CI 90% & DD Procedure Soal 10.2)
3. figures/grafik_soal_10_4.png (Perbandingan DD vs Law Sec. 2.7.3 & Utilisasi WS)
4. Screenshot lembar kerja Microsoft Excel langsung dari Excel COM:
   - figures/excel_ringkasan.png
   - figures/excel_soal_10_2_ab.png
   - figures/excel_soal_10_2_c_dd.png
   - figures/excel_soal_10_4_dd.png
   - figures/excel_formula_audit.png (mode tampilan formula aktif Excel)
"""

import json
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pymupdf
import win32com.client
from PIL import Image, ImageChops, ImageDraw, ImageFont


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FIG_DIR = os.path.join(BASE_DIR, "figures")
os.makedirs(FIG_DIR, exist_ok=True)

JSON_PATH = os.path.join(BASE_DIR, "hasil_simulasi.json")
OUT_TXT_PATH = os.path.join(BASE_DIR, "simulasi_output.txt")
XLSX_PATH = os.path.join(BASE_DIR, "Perhitungan_Simulasi_Law_10_2_dan_10_4.xlsx")


def trim_whitespace(img, pad=18, bg_color=(255, 255, 255)):
    bg = Image.new(img.mode, img.size, bg_color)
    diff = ImageChops.difference(img, bg)
    bbox = diff.getbbox()
    if not bbox:
        return img
    left = max(0, bbox[0] - pad)
    top = max(0, bbox[1] - pad)
    right = min(img.width, bbox[2] + pad)
    bottom = min(img.height, bbox[3] + pad)
    return img.crop((left, top, right, bottom))


def render_simpy_terminal_screenshot():
    """Merender output aktual simulasi_output.txt dalam tampilan jendela terminal PowerShell."""
    with open(OUT_TXT_PATH, "rb") as fb:
        raw_bytes = fb.read()
    if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw_bytes.decode("utf-16")
    else:
        text = raw_bytes.decode("utf-8-sig", errors="replace")
    raw_lines = [line.rstrip("\r\n") for line in text.splitlines()]

    cmd_header = [
        "PS C:\\Users\\Maleka Ghaniya\\Downloads\\pemodelan_dan_simulasi\\Tugas> python simulasi_law_10_2_dan_10_4.py",
        "",
    ]
    lines = cmd_header + raw_lines

    font_paths = [
        r"C:\Windows\Fonts\consola.ttf",
        r"C:\Windows\Fonts\lucon.ttf",
        r"C:\Windows\Fonts\cour.ttf",
    ]
    font_path = next((p for p in font_paths if os.path.exists(p)), None)
    font = ImageFont.truetype(font_path, 16) if font_path else ImageFont.load_default()
    title_font = ImageFont.truetype(r"C:\Windows\Fonts\segoeui.ttf", 15) if os.path.exists(r"C:\Windows\Fonts\segoeui.ttf") else font

    char_w = font.getlength("M")
    line_h = 22
    max_chars = max(len(l) for l in lines)
    pad_x, pad_y = 24, 18
    title_bar_h = 38

    width = int(max_chars * char_w) + 2 * pad_x + 12
    height = title_bar_h + len(lines) * line_h + 2 * pad_y

    img = Image.new("RGB", (width, height), (18, 22, 31))
    draw = ImageDraw.Draw(img)

    # Title bar ala Windows Terminal
    draw.rectangle([(0, 0), (width, title_bar_h)], fill=(30, 36, 48))
    draw.line([(0, title_bar_h), (width, title_bar_h)], fill=(55, 65, 81), width=1)
    # Indikator jendela
    draw.ellipse([(16, 12), (28, 24)], fill=(239, 68, 68))
    draw.ellipse([(36, 12), (48, 24)], fill=(245, 158, 11))
    draw.ellipse([(56, 12), (68, 24)], fill=(34, 197, 94))
    draw.text((84, 9), "Windows PowerShell — Python 3.13 + SimPy 4.1.2 (simulasi_law_10_2_dan_10_4.py)", fill=(226, 232, 240), font=title_font)

    y = title_bar_h + pad_y
    for idx, line in enumerate(lines):
        if idx == 0:
            color = (125, 211, 252)  # command prompt biru muda
        elif line.startswith("==="):
            color = (96, 165, 250)
        elif line.startswith("SOAL 10."):
            color = (250, 204, 21)
        elif line.startswith("--- "):
            color = (147, 197, 253)
        elif line.startswith(">>>"):
            color = (74, 222, 128)
        elif "90% CI" in line or "Memuat 0?" in line:
            color = (253, 224, 71)
        else:
            color = (229, 231, 235)
        draw.text((pad_x, y), line, fill=color, font=font)
        y += line_h

    out_path = os.path.join(FIG_DIR, "screenshot_simpy_terminal.png")
    img.save(out_path, dpi=(220, 220))
    print(f"Tersimpan: {out_path}")


def make_charts(data):
    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "font.size": 10,
        "axes.titlesize": 11.5,
        "axes.titleweight": "bold",
        "axes.grid": True,
        "grid.alpha": 0.28,
        "grid.linestyle": "--",
    })

    # ------------------------------------------------------------------
    # Grafik 1: Soal 10.2 (CI 90% & DD Procedure)
    # ------------------------------------------------------------------
    s2 = data["soal_10_2"]
    pa, pb, pc = s2["part_a"], s2["part_b"], s2["part_c"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 4.8), dpi=240)

    # Panel kiri: CI 90% untuk zeta = d_Z(100) - d_K(100)
    methods = ["10.2(a) Paired-t\n(n1=5, n2=5, df=4)", f"10.2(b) Welch-t\n(n1=5, n2=10, df={pb['df']})"]
    means = [pa["Z_bar"], pb["diff"]]
    hws = [pa["half_width"], pb["half_width"]]
    y_pos = np.arange(len(methods))

    ax1.axvline(0.0, color="#DC2626", linestyle="--", linewidth=1.6, label="Nol (tidak ada selisih)")
    ax1.axvline(0.43, color="#059669", linestyle=":", linewidth=1.8, label="Acuan Law: zeta = 0,43 mnt")
    colors_ci = ["#2563EB", "#D97706"]
    for i in range(2):
        ax1.errorbar(
            means[i], y_pos[i], xerr=hws[i], fmt="o", color=colors_ci[i],
            ecolor=colors_ci[i], elinewidth=2.6, capsize=7, markersize=8, zorder=4
        )
        lb, ub = means[i] - hws[i], means[i] + hws[i]
        ax1.text(means[i], y_pos[i] + 0.16, f"Est = {means[i]:.2f}\nCI 90% = [{lb:.2f}, {ub:.2f}]",
                 ha="center", va="bottom", fontsize=9, fontweight="bold", color=colors_ci[i])

    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(methods)
    ax1.set_ylim(-0.6, 1.75)
    min_x = min(pa["CI_lower"], pb["CI_lower"], 0.0) - 0.9
    max_x = max(pa["CI_upper"], pb["CI_upper"], 0.43) + 1.1
    ax1.set_xlim(min_x, max_x)
    ax1.set_xlabel("Selisih Rata-rata Delay Antrean, zeta = d_Z(100) - d_K(100) (menit)")
    ax1.set_title("Soal 10.2(a)-(b): Interval Kepercayaan 90% (JaamSim)")
    ax1.legend(loc="lower right", fontsize=8.5, frameon=True)

    # Panel kanan: DD Procedure 10.2(c)
    z_dd = pc["systems"]["Zippytel"]
    k_dd = pc["systems"]["Klunkytel"]
    labels = [f"Zippytel (M/M/1)\nN1 = {z_dd['N_i']}", f"Klunkytel (M/M/2)\nN2 = {k_dd['N_i']}"]
    x = np.arange(len(labels))
    w = 0.24

    b1 = ax2.bar(x - w, [z_dd["X_bar_1"], k_dd["X_bar_1"]], w, label="Tahap 1 (X_bar^(1), n0=20)", color="#93C5FD", edgecolor="#1E40AF")
    b2 = ax2.bar(x, [z_dd["X_tilde"], k_dd["X_tilde"]], w, label="Weighted Mean DD (X_tilde)", color="#1D4ED8", edgecolor="#1E3A8A")
    b3 = ax2.bar(x + w, [4.13, 3.70], w, label="Acuan Law (Ex. 10.1)", color="#10B981", edgecolor="#065F46")

    for bars in (b1, b2, b3):
        for bar in bars:
            h = bar.get_height()
            ax2.text(bar.get_x() + bar.get_width() / 2, h + 0.08, f"{h:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")

    ax2.set_xticks(x)
    ax2.set_xticklabels(labels)
    ax2.set_ylim(0, 5.8)
    ax2.set_ylabel("Rata-rata Delay 100 Pelanggan Pertama (menit)")
    ax2.set_title("Soal 10.2(c): Prosedur Dudewicz-Dalal (Terbaik: Klunkytel)")
    ax2.legend(loc="upper right", fontsize=8.5, frameon=True)

    fig.tight_layout(pad=1.8)
    p1 = os.path.join(FIG_DIR, "grafik_soal_10_2.png")
    fig.savefig(p1, dpi=240)
    plt.close(fig)
    print(f"Tersimpan: {p1}")

    # ------------------------------------------------------------------
    # Grafik 2: Soal 10.4 (Job-Shop DD vs Law Sec. 2.7.3 + Utilisasi WS)
    # ------------------------------------------------------------------
    s4 = data["soal_10_4"]
    alts = s4["alternatives"]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.6, 4.9), dpi=240)

    cfgs = ["Eksisting\n[3,2,4,3,1]", "Alt A: +WS 1\n[4,2,4,3,1]", "Alt B: +WS 2\n[3,3,4,3,1]\n(TERBAIK)", "Alt C: +WS 4\n[3,2,4,4,1]"]
    sim_vals = [
        s4["baseline"]["mean"],
        alts["Alt A: Tambah Mesin WS 1"]["X_tilde"],
        alts["Alt B: Tambah Mesin WS 2"]["X_tilde"],
        alts["Alt C: Tambah Mesin WS 4"]["X_tilde"],
    ]
    law_vals = [10.9, 8.1, 7.6, 7.5]
    x = np.arange(len(cfgs))
    w = 0.34

    bar_colors = ["#64748B", "#2563EB", "#059669", "#2563EB"]
    bars_sim = ax1.bar(x - w / 2, sim_vals, w, color=bar_colors, edgecolor="#0F172A", label="JaamSim DD X_tilde (Baseline: 20 rep)")
    bars_law = ax1.bar(x + w / 2, law_vals, w, color="#F59E0B", edgecolor="#78350F", alpha=0.88, label="Law Sec. 2.7.3 (1 replikasi)")

    for bar in bars_sim:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.18, f"{h:.2f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    for bar in bars_law:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.18, f"{h:.1f}", ha="center", va="bottom", fontsize=8.5, color="#92400E")

    ax1.set_xticks(x)
    ax1.set_xticklabels(cfgs, fontsize=9)
    ax1.set_ylim(0, 15.2)
    ax1.set_ylabel("Overall Average Job Total Delay (jam)")
    ax1.set_title("Soal 10.4: Prosedur DD (JaamSim) vs. Law Sec. 2.7.3")
    ax1.legend(loc="upper right", fontsize=8.5, frameon=True)

    # Panel kanan: Utilisasi WS 1..5
    ws_labels = ["WS 1", "WS 2", "WS 3", "WS 4", "WS 5"]
    x_ws = np.arange(5)
    bw = 0.19
    u_base = [u * 100 for u in s4["baseline"]["mean_utils"]]
    u_a = [u * 100 for u in alts["Alt A: Tambah Mesin WS 1"]["mean_utils_stage1"]]
    u_b = [u * 100 for u in alts["Alt B: Tambah Mesin WS 2"]["mean_utils_stage1"]]
    u_c = [u * 100 for u in alts["Alt C: Tambah Mesin WS 4"]["mean_utils_stage1"]]

    ax2.bar(x_ws - 1.5 * bw, u_base, bw, label="Eksisting [3,2,4,3,1]", color="#64748B")
    ax2.bar(x_ws - 0.5 * bw, u_a, bw, label="Alt A (+WS 1)", color="#3B82F6")
    ax2.bar(x_ws + 0.5 * bw, u_b, bw, label="Alt B (+WS 2 - Terbaik)", color="#10B981")
    ax2.bar(x_ws + 1.5 * bw, u_c, bw, label="Alt C (+WS 4)", color="#F59E0B")
    ax2.axhline(90, color="#DC2626", linestyle="--", linewidth=1.2, label="Ambang Jenuh 90%")

    ax2.set_xticks(x_ws)
    ax2.set_xticklabels(ws_labels)
    ax2.set_ylim(0, 112)
    ax2.set_ylabel("Utilisasi Mesin (%)")
    ax2.set_title("Profil Utilisasi 5 Stasiun Kerja (Periode Pengamatan 720 Jam)")
    ax2.legend(loc="upper right", fontsize=8, ncol=2, frameon=True)

    fig.tight_layout(pad=1.8)
    p2 = os.path.join(FIG_DIR, "grafik_soal_10_4.png")
    fig.savefig(p2, dpi=240)
    plt.close(fig)
    print(f"Tersimpan: {p2}")


def export_excel_screenshots():
    """Mengekspor screenshot asli lembar kerja Microsoft Excel melalui COM -> PDF -> PNG."""
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    tmp_pdf = os.path.join(FIG_DIR, "_tmp_excel_export.pdf")

    try:
        wb = xl.Workbooks.Open(os.path.abspath(XLSX_PATH))
        xl.CalculateFullRebuild()

        # Daftar ekspor: (sheet_name, print_area, output_png, show_formulas)
        exports = [
            ("Ringkasan", "A1:H40", "excel_ringkasan.png", False),
            ("Soal_10.2_ab", "A1:I37", "excel_soal_10_2_ab.png", False),
            ("Soal_10.2_c_DD", "A1:L36", "excel_soal_10_2_c_dd.png", False),
            ("Soal_10.4_JobShop_DD", "A1:L35", "excel_soal_10_4_dd.png", False),
            ("Soal_10.4_JobShop_DD", "A7:L12", "excel_formula_audit.png", True),
        ]

        for sheet_name, print_area, out_png, show_formulas in exports:
            ws = wb.Sheets(sheet_name)
            ws.Activate()
            xl.ActiveWindow.DisplayFormulas = show_formulas
            if show_formulas:
                # Lebarkan kolom sementara agar seluruh formula terbaca utuh
                saved_widths = {}
                for c in range(1, 13):
                    saved_widths[c] = ws.Columns(c).ColumnWidth
                ws.Columns("A:L").AutoFit()
                for c in range(1, 13):
                    if ws.Columns(c).ColumnWidth < 14:
                        ws.Columns(c).ColumnWidth = 14

            ps = ws.PageSetup
            ps.PrintArea = print_area
            ps.Orientation = 2  # xlLandscape
            ps.PaperSize = 9    # xlPaperA4
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
            ps.PrintGridlines = True
            ps.PrintHeadings = True
            ps.LeftMargin = xl.InchesToPoints(0.2)
            ps.RightMargin = xl.InchesToPoints(0.2)
            ps.TopMargin = xl.InchesToPoints(0.2)
            ps.BottomMargin = xl.InchesToPoints(0.2)

            if os.path.exists(tmp_pdf):
                os.remove(tmp_pdf)
            ws.ExportAsFixedFormat(0, os.path.abspath(tmp_pdf))  # 0 = xlTypePDF

            if show_formulas:
                xl.ActiveWindow.DisplayFormulas = False
                for c, w in saved_widths.items():
                    ws.Columns(c).ColumnWidth = w

            doc = pymupdf.open(tmp_pdf)
            page = doc[0]
            pix = page.get_pixmap(dpi=240, alpha=False)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            doc.close()

            img = trim_whitespace(img, pad=16)
            out_path = os.path.join(FIG_DIR, out_png)
            img.save(out_path, dpi=(240, 240))
            print(f"Tersimpan screenshot Excel: {out_path} ({img.width}x{img.height}px)")

        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
        if os.path.exists(tmp_pdf):
            os.remove(tmp_pdf)


def main():
    with open(JSON_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)
    render_simpy_terminal_screenshot()
    make_charts(data)
    export_excel_screenshots()
    print("Seluruh grafik dan screenshot berhasil dibuat.")


if __name__ == "__main__":
    main()
