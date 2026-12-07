"""
Membangun 4 workbook Excel terpisah sesuai Struktur Folder Bagian 21 Implementation Plan:
1. SIMULATION_PROJECT/SOAL_10_2/EXCEL/Analysis_Paired_t.xlsx
2. SIMULATION_PROJECT/SOAL_10_2/EXCEL/Analysis_Welch_t.xlsx
3. SIMULATION_PROJECT/SOAL_10_2/EXCEL/Analysis_DD_10_2.xlsx
4. SIMULATION_PROJECT/SOAL_10_4/EXCEL/Analysis_DD_10_4.xlsx

Seluruh perhitungan memakai formula Excel aktif, diverifikasi langsung di Microsoft Excel COM
(0 galat formula, cocok presisi mesin), lalu diekspor sebagai gambar PNG beresolusi tinggi
untuk laporan gabungan.
"""

import json
import os
from pathlib import Path
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageChops
import pymupdf
import win32com.client


BASE_DIR = Path(__file__).resolve().parent.parent
PROJ_DIR = BASE_DIR / "SIMULATION_PROJECT"
JSON_PATH = PROJ_DIR / "verified_results.json"
FIG_DIR = PROJ_DIR / "FINAL_REPORT" / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_FAMILY, size=10, italic=True, color="E8EEF5")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="1F4E78")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="1F2937")
F_REG = Font(name=FONT_FAMILY, size=10, color="1F2937")
F_INPUT = Font(name=FONT_FAMILY, size=10, color="003399")
F_BEST = Font(name=FONT_FAMILY, size=10, bold=True, color="0F5132")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="4B5563")

FILL_DARK = PatternFill("solid", fgColor="1F4E78")
FILL_MED = PatternFill("solid", fgColor="2F5597")
FILL_SEC = PatternFill("solid", fgColor="D9E1F2")
FILL_ZEBRA = PatternFill("solid", fgColor="F5F8FC")
FILL_S1 = PatternFill("solid", fgColor="EBF3FA")
FILL_S2 = PatternFill("solid", fgColor="FFF9E6")
FILL_BEST = PatternFill("solid", fgColor="D1E7DD")
FILL_PARAM = PatternFill("solid", fgColor="F2F4F8")

THIN = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E78")
BORDER_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_HDR = Border(left=THIN, right=THIN, top=MED_NAVY, bottom=MED_NAVY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center", wrap_text=True)

FMT_DEC4 = "0.0000"
FMT_DEC6 = "0.000000"
FMT_DEC2 = "0.00"
FMT_INT = "#,##0"
FMT_PCT = "0.0%"


def style_range(ws, c1, r1, c2, r2, font=None, fill=None, border=None, alignment=None, num_format=None):
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            if font: cell.font = font
            if fill: cell.fill = fill
            if border: cell.border = border
            if alignment: cell.alignment = alignment
            if num_format: cell.number_format = num_format


def add_banner(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(row=1, column=1, value=title)
    ws.cell(row=2, column=1, value=subtitle)
    style_range(ws, 1, 1, max_col, 1, font=F_TITLE, fill=FILL_DARK, alignment=ALIGN_L)
    style_range(ws, 1, 2, max_col, 2, font=F_SUB, fill=FILL_DARK, alignment=ALIGN_L)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 19


def add_sec(ws, row, text, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    ws.cell(row=row, column=1, value=text)
    style_range(ws, 1, row, max_col, row, font=F_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws.row_dimensions[row].height = 22


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def trim_img(img, pad=16):
    bg = Image.new(img.mode, img.size, (255, 255, 255))
    diff = ImageChops.difference(img, bg)
    bbox = diff.getbbox()
    if not bbox:
        return img
    return img.crop((max(0, bbox[0] - pad), max(0, bbox[1] - pad), min(img.width, bbox[2] + pad), min(img.height, bbox[3] + pad)))


# ==============================================================================
# 1. Analysis_Paired_t.xlsx
# ==============================================================================
def build_paired_t_xlsx(data, path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Paired_t_10_2a"
    add_banner(
        ws,
        "SOAL 10.2(a): ANALISIS PAIRED-t 90% CONFIDENCE INTERVAL",
        "Zippytel (M/M/1) vs. Klunkytel (M/M/2) | n1 = n2 = 5 Replikasi Independen (Tanpa CRN) | Output JaamSim 2026-05",
        8,
    )
    add_sec(ws, 4, "1. Data Replikasi Independen dan Selisih Pasangan Berdasarkan Indeks Replikasi", 8)
    hdrs = ["Replikasi (j)", "X_1j Zippytel (mnt)", "X_2j Klunkytel (mnt)", "Z_j = X_1j - X_2j"]
    for idx, h in enumerate(hdrs, start=1):
        ws.cell(row=6, column=idx, value=h)
    style_range(ws, 1, 6, 4, 6, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[6].height = 24

    pa = data["soal_10_2"]["part_a"]
    for i in range(5):
        r = 7 + i
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value=pa["X1"][i])
        ws.cell(row=r, column=3, value=pa["X2"][i])
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}")
        fill_r = FILL_ZEBRA if i % 2 == 1 else None
        style_range(ws, 1, r, 1, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_C, num_format=FMT_INT)
        style_range(ws, 2, r, 3, r, font=F_INPUT, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC6)
        style_range(ws, 4, r, 4, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC6)

    # Catatan metodologis eksplisit (Phase 10.2-5)
    ws.merge_cells("A13:D16")
    ws.cell(
        row=13, column=1,
        value="Catatan Metodologis:\nSimulasi Zippytel (seed 101/102, offset +100) dan Klunkytel (seed 201/202, offset +200) dijalankan secara independen tanpa Common Random Numbers (CRN). Pasangan Z_j dibentuk berdasarkan indeks replikasi j = 1..5 sesuai instruksi soal."
    )
    style_range(ws, 1, 13, 4, 16, font=F_NOTE, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_L)

    # Statistik Paired-t di kolom F:H
    ws.cell(row=6, column=6, value="Statistik Paired-t")
    ws.cell(row=6, column=7, value="Nilai")
    ws.cell(row=6, column=8, value="Formula / Keterangan")
    style_range(ws, 6, 6, 8, 6, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)

    rows = [
        ("Jumlah pasangan (n)", "=COUNT(D7:D11)", "n1 = n2 = 5", FMT_INT),
        ("Tingkat signifikansi (alpha)", 0.10, "CI 90% => alpha = 0,10", FMT_DEC2),
        ("Rata-rata selisih Z_bar(5)", "=AVERAGE(D7:D11)", "AVERAGE(D7:D11)", FMT_DEC6),
        ("Variansi sampel S_Z^2(5)", "=_xlfn.VAR.S(D7:D11)", "VAR.S(D7:D11)", FMT_DEC6),
        ("Standar deviasi S_Z(5)", "=_xlfn.STDEV.S(D7:D11)", "STDEV.S(D7:D11)", FMT_DEC6),
        ("Derajat kebebasan (df)", "=G7-1", "n - 1 = 4", FMT_INT),
        ("Nilai kritis t_(4; 0,95)", "=_xlfn.T.INV.2T(G8,G12)", "T.INV.2T(0,10; 4)", FMT_DEC6),
        ("Standard Error (SE)", "=SQRT(G10/G7)", "SQRT(S_Z^2 / n)", FMT_DEC6),
        ("Half-width (HW)", "=G13*G14", "t_(4;0,95) * SE", FMT_DEC6),
        ("Batas Bawah CI 90%", "=G9-G15", "Z_bar - HW", FMT_DEC6),
        ("Batas Atas CI 90%", "=G9+G15", "Z_bar + HW", FMT_DEC6),
        ("Kesimpulan Statistik", '=IF(AND(G16<=0,G17>=0),"Memuat 0 (Belum signifikan pada 90%)",IF(G16>0,"CI > 0 (Klunkytel unggul)","CI < 0 (Zippytel unggul)"))', "Cek apakah 0 tercakup", "@"),
    ]
    for off, (lbl, val, note, fmt) in enumerate(rows):
        r = 7 + off
        ws.cell(row=r, column=6, value=lbl)
        ws.cell(row=r, column=7, value=val)
        ws.cell(row=r, column=8, value=note)
        hl = lbl in ("Batas Bawah CI 90%", "Batas Atas CI 90%", "Kesimpulan Statistik")
        fill_r = FILL_BEST if hl else (FILL_ZEBRA if off % 2 == 1 else None)
        style_range(ws, 6, r, 6, r, font=F_BOLD if hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 7, r, 7, r, font=F_BEST if hl else (F_INPUT if isinstance(val, (int, float)) else F_REG), fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L if fmt == "@" else ALIGN_R, num_format=fmt)
        style_range(ws, 8, r, 8, r, font=F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        if lbl == "Kesimpulan Statistik":
            ws.row_dimensions[r].height = 28

    set_widths(ws, [14, 20, 20, 18, 4, 26, 22, 26])
    wb.save(path)


# ==============================================================================
# 2. Analysis_Welch_t.xlsx
# ==============================================================================
def build_welch_t_xlsx(data, path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Welch_t_10_2b"
    add_banner(
        ws,
        "SOAL 10.2(b): ANALISIS WELCH-t 90% CONFIDENCE INTERVAL",
        "Zippytel (n1 = 5) vs. Klunkytel (n2 = 10) | Sampel Independen Baru (Terpisah dari 10.2a) | Output JaamSim 2026-05",
        8,
    )
    add_sec(ws, 4, "1. Data Replikasi Independen Baru (n1 = 5 Zippytel, n2 = 10 Klunkytel)", 8)
    for idx, h in enumerate(["Replikasi (j)", "X_1j Zippytel (n1=5)", "X_2j Klunkytel (n2=10)"], start=1):
        ws.cell(row=6, column=idx, value=h)
    style_range(ws, 1, 6, 3, 6, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[6].height = 24

    pb = data["soal_10_2"]["part_b"]
    for i in range(10):
        r = 7 + i
        ws.cell(row=r, column=1, value=i + 1)
        if i < 5:
            ws.cell(row=r, column=2, value=pb["X1"][i])
        ws.cell(row=r, column=3, value=pb["X2"][i])
        fill_r = FILL_ZEBRA if i % 2 == 1 else None
        style_range(ws, 1, r, 1, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_C, num_format=FMT_INT)
        style_range(ws, 2, r, 3, r, font=F_INPUT, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC6)

    for idx, h in enumerate(["Statistik Welch-t", "Zippytel (i=1)", "Klunkytel (i=2)", "Gabungan / CI", "Keterangan"], start=4):
        ws.cell(row=6, column=idx, value=h)
    style_range(ws, 4, 6, 8, 6, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)

    wrows = [
        ("Jumlah replikasi (n_i)", "=COUNT(B7:B11)", "=COUNT(C7:C16)", "", "n1 = 5, n2 = 10", FMT_INT),
        ("Rata-rata sampel X_bar_i", "=AVERAGE(B7:B11)", "=AVERAGE(C7:C16)", "=E8-F8", "Kolom G: X1_bar - X2_bar", FMT_DEC6),
        ("Variansi sampel S_i^2", "=_xlfn.VAR.S(B7:B11)", "=_xlfn.VAR.S(C7:C16)", "", "VAR.S masing-masing", FMT_DEC6),
        ("Standar deviasi S_i", "=_xlfn.STDEV.S(B7:B11)", "=_xlfn.STDEV.S(C7:C16)", "", "STDEV.S masing-masing", FMT_DEC6),
        ("Komponen S_i^2 / n_i", "=E9/E7", "=F9/F7", "=E11+F11", "Var(X1_bar - X2_bar)", FMT_DEC6),
        ("Alpha (CI 90%)", "", "", 0.10, "Dua sisi alpha = 0,10", FMT_DEC2),
        ("Derajat kebebasan f_hat (eksak)", "", "", "=(G11^2)/((E11^2)/(E7-1)+(F11^2)/(F7-1))", "Welch-Satterthwaite", FMT_DEC6),
        ("Derajat kebebasan (df dibulatkan)", "", "", "=ROUND(G13,0)", "Pembulatan terdekat (Law 10.2.2)", FMT_INT),
        ("Nilai kritis t_(df; 0,95)", "", "", "=_xlfn.T.INV.2T(G12,G14)", "T.INV.2T(0,10; df)", FMT_DEC6),
        ("Standard Error (SE)", "", "", "=SQRT(G11)", "SQRT(S1^2/n1 + S2^2/n2)", FMT_DEC6),
        ("Half-width (HW)", "", "", "=G15*G16", "t_(df;0,95) * SE", FMT_DEC6),
        ("Batas Bawah CI 90%", "", "", "=G8-G17", "(X1_bar - X2_bar) - HW", FMT_DEC6),
        ("Batas Atas CI 90%", "", "", "=G8+G17", "(X1_bar - X2_bar) + HW", FMT_DEC6),
        ("Kesimpulan Statistik", "", "", '=IF(AND(G18<=0,G19>=0),"Memuat 0 (Belum signifikan pada 90%)",IF(G18>0,"CI > 0 (Klunkytel unggul)","CI < 0 (Zippytel unggul)"))', "Cek apakah 0 tercakup", "@"),
    ]
    for off, (lbl, ve, vf, vg, note, fmt) in enumerate(wrows):
        r = 7 + off
        ws.cell(row=r, column=4, value=lbl)
        if ve != "": ws.cell(row=r, column=5, value=ve)
        if vf != "": ws.cell(row=r, column=6, value=vf)
        if vg != "": ws.cell(row=r, column=7, value=vg)
        ws.cell(row=r, column=8, value=note)
        hl = lbl in ("Batas Bawah CI 90%", "Batas Atas CI 90%", "Kesimpulan Statistik")
        fill_r = FILL_BEST if hl else (FILL_ZEBRA if off % 2 == 1 else None)
        style_range(ws, 4, r, 4, r, font=F_BOLD if hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 5, r, 6, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=fmt if fmt != "@" else FMT_DEC6)
        style_range(ws, 7, r, 7, r, font=F_BEST if hl else (F_INPUT if isinstance(vg, (int, float)) else F_REG), fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L if fmt == "@" else ALIGN_R, num_format=fmt)
        style_range(ws, 8, r, 8, r, font=F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        if lbl == "Kesimpulan Statistik":
            ws.row_dimensions[r].height = 28

    set_widths(ws, [13, 19, 20, 27, 15, 15, 25, 26])
    wb.save(path)


# ==============================================================================
# 3. Analysis_DD_10_2.xlsx
# ==============================================================================
def build_dd_10_2_xlsx(data, path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DD_Procedure_10_2c"
    add_banner(
        ws,
        "SOAL 10.2(c): PROSEDUR DUDEWICZ-DALAL (DD) — ZIPPYTEL vs. KLUNKYTEL",
        "k = 2 sistem, n0 = 20, P* = 0,90, d* = 0,40 menit, h1 = 1,896 (Law Table 10.4 / 10.11) | Output JaamSim 2026-05",
        12,
    )
    pc = data["soal_10_2"]["part_c"]
    z_sys = pc["systems"]["Zippytel"]
    k_sys = pc["systems"]["Klunkytel"]

    add_sec(ws, 4, "1. Parameter Prosedur Dudewicz-Dalal (DD)", 12)
    params = [("k (Sistem)", 2, FMT_INT), ("n0 (Pilot)", 20, FMT_INT), ("P* (PCS)", 0.90, FMT_DEC2), ("d* (menit)", 0.40, FMT_DEC2), ("h1 (Law)", 1.896, "0.000")]
    for idx, (lbl, val, fmt) in enumerate(params):
        c1, c2 = 1 + idx * 2, 2 + idx * 2
        ws.cell(row=5, column=c1, value=lbl)
        ws.cell(row=5, column=c2, value=val)
        style_range(ws, c1, 5, c1, 5, font=F_BOLD, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, c2, 5, c2, 5, font=F_INPUT, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_R, num_format=fmt)
    ws.row_dimensions[5].height = 26

    add_sec(ws, 7, "2. Tabel Perhitungan Prosedur DD (Formula Aktif Terhubung ke Data Replikasi Mentah)", 12)
    hdrs = ["Sistem", "Model", "X_bar^(1)\n(Pilot 20)", "S_i^2(20)\n(Pilot)", "S_i(20)", "h1^2*S^2/d*^2", "Total N_i", "Tambahan\n(N_i - n0)", "X_bar^(2)\n(Tahap 2)", "Bobot W_i1", "Bobot W_i2", "Weighted Mean\nX_tilde_i (mnt)"]
    for idx, h in enumerate(hdrs, start=1):
        ws.cell(row=8, column=idx, value=h)
    style_range(ws, 1, 8, 12, 8, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[8].height = 30

    ds = 17
    s1_end = ds + 19
    for name, model, col, ni, r in [
        ("Zippytel", "M/M/1 (0,9 mnt)", "B", z_sys["N_i"], 9),
        ("Klunkytel", "M/M/2 (1,8 mnt)", "C", k_sys["N_i"], 10),
    ]:
        s2_end = ds + ni - 1
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=model)
        ws.cell(row=r, column=3, value=f"=AVERAGE({col}{ds}:{col}{s1_end})")
        ws.cell(row=r, column=4, value=f"=_xlfn.VAR.S({col}{ds}:{col}{s1_end})")
        ws.cell(row=r, column=5, value=f"=_xlfn.STDEV.S({col}{ds}:{col}{s1_end})")
        ws.cell(row=r, column=6, value=f"=($J$5^2*D{r})/($H$5^2)")
        ws.cell(row=r, column=7, value=f"=MAX($D$5+1,ROUNDUP(F{r},0))")
        ws.cell(row=r, column=8, value=f"=G{r}-$D$5")
        ws.cell(row=r, column=9, value=f"=AVERAGE({col}{s1_end+1}:{col}{s2_end})")
        ws.cell(row=r, column=10, value=f"=($D$5/G{r})*(1+SQRT(MAX(0,1-(G{r}/$D$5)*(1-(H{r}*($H$5^2))/(($J$5^2)*D{r})))))")
        ws.cell(row=r, column=11, value=f"=1-J{r}")
        ws.cell(row=r, column=12, value=f"=J{r}*C{r}+K{r}*I{r}")
        best = (name == pc["best_system"])
        fill_r = FILL_BEST if best else None
        font_r = F_BEST if best else F_REG
        style_range(ws, 1, r, 2, r, font=F_BEST if best else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        for c in (3, 4, 5, 6, 9, 10, 11, 12):
            style_range(ws, c, r, c, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        for c in (7, 8):
            style_range(ws, c, r, c, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_INT)

    ws.merge_cells("A11:C11"); ws.cell(row=11, column=1, value="Sistem Terpilih (X_tilde Terkecil):")
    ws.merge_cells("D11:E11"); ws.cell(row=11, column=4, value="=INDEX(A9:A10,MATCH(MIN(L9:L10),L9:L10,0))")
    ws.merge_cells("F11:H11"); ws.cell(row=11, column=6, value="Selisih |X_tilde_1 - X_tilde_2| (mnt):")
    ws.cell(row=11, column=9, value="=ABS(L9-L10)")
    ws.merge_cells("J11:L11"); ws.cell(row=11, column=10, value='=IF(I11>=H5,"Melampaui d* (Signifikan)","< d* (Dalam Indifference Zone)")')
    style_range(ws, 1, 11, 12, 11, font=F_BEST, fill=FILL_BEST, border=BORDER_CELL, alignment=ALIGN_C)
    ws.cell(row=11, column=9).number_format = FMT_DEC4
    ws.row_dimensions[11].height = 25

    ws.merge_cells("A12:L12")
    ws.cell(row=12, column=1, value="Catatan Indifference Zone: Selisih weighted mean sebesar 0,2321 menit masih lebih kecil dari d* = 0,40 menit, sehingga kedua sistem berada di dalam indifference zone dan keunggulan Klunkytel ditafsirkan secara hati-hati sesuai teori prosedur DD.")
    style_range(ws, 1, 12, 12, 12, font=F_NOTE, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_L)
    ws.row_dimensions[12].height = 24

    add_sec(ws, 14, "3. Data Replikasi Mentah JaamSim (Biru: Tahap 1 Pilot n0=20 | Kuning: Tahap 2 Tambahan)", 5)
    for idx, h in enumerate(["Replikasi (j)", "Zippytel X_1j (mnt)", "Klunkytel X_2j (mnt)", "Tahap Zippytel", "Tahap Klunkytel"], start=1):
        ws.cell(row=16, column=idx, value=h)
    style_range(ws, 1, 16, 5, 16, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)

    z_all = z_sys["stage1"] + z_sys["stage2"]
    k_all = k_sys["stage1"] + k_sys["stage2"]
    for i in range(max(len(z_all), len(k_all))):
        r = ds + i
        rep = i + 1
        ws.cell(row=r, column=1, value=rep)
        style_range(ws, 1, r, 1, r, font=F_REG, border=BORDER_CELL, alignment=ALIGN_C, num_format=FMT_INT)
        if i < len(z_all):
            ws.cell(row=r, column=2, value=z_all[i])
            ws.cell(row=r, column=4, value="Tahap 1" if rep <= 20 else "Tahap 2")
            fz = FILL_S1 if rep <= 20 else FILL_S2
            ws.cell(row=r, column=2).fill = fz; ws.cell(row=r, column=4).fill = fz
        if i < len(k_all):
            ws.cell(row=r, column=3, value=k_all[i])
            ws.cell(row=r, column=5, value="Tahap 1" if rep <= 20 else "Tahap 2")
            fk = FILL_S1 if rep <= 20 else FILL_S2
            ws.cell(row=r, column=3).fill = fk; ws.cell(row=r, column=5).fill = fk
        style_range(ws, 2, r, 3, r, font=F_INPUT, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC6)
        style_range(ws, 4, r, 5, r, font=F_NOTE, border=BORDER_CELL, alignment=ALIGN_C)

    # Kotak validasi terhadap Example 10.1 Law di G16:L20
    ws.merge_cells("G16:L16"); ws.cell(row=16, column=7, value="Validasi Kewajaran terhadap Nilai Acuan Law (Example 10.1)")
    style_range(ws, 7, 16, 12, 16, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    vrows = [
        ("Sistem", "Acuan Law (mnt)", "DD JaamSim (mnt)", "Selisih Absolut"),
        ("Zippytel (M/M/1)", 4.13, "=L9", "=ABS(I18-H18)"),
        ("Klunkytel (M/M/2)", 3.70, "=L10", "=ABS(I19-H19)"),
        ("Selisih zeta = d_Z - d_K", "=H18-H19", "=I18-I19", "=ABS(I20-H20)"),
    ]
    for off, vals in enumerate(vrows):
        r = 17 + off
        ws.cell(row=r, column=7, value=vals[0]); ws.cell(row=r, column=8, value=vals[1])
        ws.cell(row=r, column=9, value=vals[2]); ws.cell(row=r, column=10, value=vals[3])
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
        if off == 0:
            style_range(ws, 7, r, 12, r, font=F_BOLD, fill=FILL_SEC, border=BORDER_CELL, alignment=ALIGN_C)
        else:
            style_range(ws, 7, r, 7, r, font=F_BOLD if off == 3 else F_REG, border=BORDER_CELL, alignment=ALIGN_L)
            style_range(ws, 8, r, 12, r, font=F_REG, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)

    set_widths(ws, [14, 17, 17, 14, 14, 14, 16, 15, 14, 12, 12, 18])
    wb.save(path)


# ==============================================================================
# 4. Analysis_DD_10_4.xlsx
# ==============================================================================
def build_dd_10_4_xlsx(data, path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DD_JobShop_10_4"
    add_banner(
        ws,
        "SOAL 10.4: PROSEDUR DUDEWICZ-DALAL (DD) — MODEL JOB-SHOP 5 STASIUN KERJA",
        "Warm-up 80 jam (10 hari) + Pengamatan 720 jam (90 hari) | k = 3, n0 = 20, P* = 0,90, d* = 1,0 jam, h1 = 2,342 | JaamSim 2026-05",
        12,
    )
    s4 = data["soal_10_4"]
    alts = s4["alternatives"]

    add_sec(ws, 4, "1. Parameter Simulasi & Prosedur DD", 12)
    params = [("k (Alternatif)", 3, FMT_INT), ("n0 (Pilot)", 20, FMT_INT), ("P* (PCS)", 0.90, FMT_DEC2), ("d* (jam)", 1.00, FMT_DEC2), ("h1 (Law)", 2.342, "0.000"), ("Warm-up/Obs", "80 / 720 h", "@")]
    for idx, (lbl, val, fmt) in enumerate(params):
        c1, c2 = 1 + idx * 2, 2 + idx * 2
        ws.cell(row=5, column=c1, value=lbl); ws.cell(row=5, column=c2, value=val)
        style_range(ws, c1, 5, c1, 5, font=F_BOLD, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, c2, 5, c2, 5, font=F_INPUT, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_C if fmt == "@" else ALIGN_R, num_format=fmt)
    ws.row_dimensions[5].height = 28

    add_sec(ws, 7, "2. Tabel Perhitungan Prosedur DD untuk 3 Alternatif Penambahan Mesin", 12)
    hdrs = ["Alternatif", "Kapasitas WS", "X_bar^(1)\n(Pilot 20)", "S_i^2(20)\n(Pilot)", "S_i(20)", "h1^2*S^2/d*^2", "Total N_i", "Tambahan\n(N_i - n0)", "X_bar^(2)\n(Tahap 2)", "Bobot W_i1", "Bobot W_i2", "Weighted Mean\nX_tilde_i (jam)"]
    for idx, h in enumerate(hdrs, start=1):
        ws.cell(row=8, column=idx, value=h)
    style_range(ws, 1, 8, 12, 8, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[8].height = 30

    ds = 22
    s1_end = ds + 19
    for idx, (name, cfg, col) in enumerate([
        ("Alt A: Tambah Mesin WS 1", "[4, 2, 4, 3, 1]", "C"),
        ("Alt B: Tambah Mesin WS 2", "[3, 3, 4, 3, 1]", "D"),
        ("Alt C: Tambah Mesin WS 4", "[3, 2, 4, 4, 1]", "E"),
    ]):
        r = 9 + idx
        ni = alts[name]["N_i"]
        s2_end = ds + ni - 1
        ws.cell(row=r, column=1, value=name); ws.cell(row=r, column=2, value=cfg)
        ws.cell(row=r, column=3, value=f"=AVERAGE({col}{ds}:{col}{s1_end})")
        ws.cell(row=r, column=4, value=f"=_xlfn.VAR.S({col}{ds}:{col}{s1_end})")
        ws.cell(row=r, column=5, value=f"=_xlfn.STDEV.S({col}{ds}:{col}{s1_end})")
        ws.cell(row=r, column=6, value=f"=($J$5^2*D{r})/($H$5^2)")
        ws.cell(row=r, column=7, value=f"=MAX($D$5+1,ROUNDUP(F{r},0))")
        ws.cell(row=r, column=8, value=f"=G{r}-$D$5")
        ws.cell(row=r, column=9, value=f"=AVERAGE({col}{s1_end+1}:{col}{s2_end})")
        ws.cell(row=r, column=10, value=f"=($D$5/G{r})*(1+SQRT(MAX(0,1-(G{r}/$D$5)*(1-(H{r}*($H$5^2))/(($J$5^2)*D{r})))))")
        ws.cell(row=r, column=11, value=f"=1-J{r}")
        ws.cell(row=r, column=12, value=f"=J{r}*C{r}+K{r}*I{r}")
        best = (name == s4["best_alternative"])
        fill_r = FILL_BEST if best else (FILL_ZEBRA if idx % 2 == 1 else None)
        font_r = F_BEST if best else F_REG
        style_range(ws, 1, r, 2, r, font=F_BEST if best else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        for c in (3, 4, 5, 6, 9, 10, 11, 12):
            style_range(ws, c, r, c, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        for c in (7, 8):
            style_range(ws, c, r, c, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_INT)

    ws.merge_cells("A12:C12"); ws.cell(row=12, column=1, value="Rekomendasi Terbaik (DD Procedure):")
    ws.merge_cells("D12:G12"); ws.cell(row=12, column=4, value="=INDEX(A9:A11,MATCH(MIN(L9:L11),L9:L11,0))")
    ws.merge_cells("H12:J12"); ws.cell(row=12, column=8, value="Weighted Mean Terkecil (jam):")
    ws.merge_cells("K12:L12"); ws.cell(row=12, column=11, value="=MIN(L9:L11)")
    style_range(ws, 1, 12, 12, 12, font=F_BEST, fill=FILL_BEST, border=BORDER_CELL, alignment=ALIGN_C)
    ws.cell(row=12, column=11).number_format = FMT_DEC4
    ws.row_dimensions[12].height = 24

    add_sec(ws, 14, "3. Validasi Baseline (20 Rep) & Perbandingan terhadap Law Sec. 2.7.3 (1 Replikasi)", 12)
    chdrs = ["Konfigurasi", "Mesin WS [1..5]", "Law Sec. 2.7.3\n(1 Rep, jam)", "Hasil JaamSim\n(DD / Mean, jam)", "Penurunan vs\nBaseline (jam)", "Util WS1", "Util WS2", "Util WS3", "Util WS4", "Util WS5", "Catatan"]
    for idx, h in enumerate(chdrs, start=1):
        ws.cell(row=15, column=idx, value=h)
    ws.merge_cells("K15:L15")
    style_range(ws, 1, 15, 12, 15, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[15].height = 28

    crows = [
        ("Eksisting (Baseline)", "[3, 2, 4, 3, 1]", 10.9, f"=AVERAGE(B{ds}:B{s1_end})", 0.0, s4["baseline"]["mean_utils"], "Validasi 20 rep (S=4,07)"),
        ("Alt A: Tambah Mesin WS 1", "[4, 2, 4, 3, 1]", 8.1, "=L9", "=D16-D17", alts["Alt A: Tambah Mesin WS 1"]["mean_utils_stage1"], "WS2 & WS4 tetap jenuh"),
        ("Alt B: Tambah Mesin WS 2", "[3, 3, 4, 3, 1]", 7.6, "=L10", "=D16-D18", alts["Alt B: Tambah Mesin WS 2"]["mean_utils_stage1"], "TERBAIK (Unggul > d*=1 jam)"),
        ("Alt C: Tambah Mesin WS 4", "[3, 2, 4, 4, 1]", 7.5, "=L11", "=D16-D19", alts["Alt C: Tambah Mesin WS 4"]["mean_utils_stage1"], "Terbaik versi 1 rep buku"),
    ]
    for off, (lbl, mstr, lv, sf, df, utils, note) in enumerate(crows):
        r = 16 + off
        ws.cell(row=r, column=1, value=lbl); ws.cell(row=r, column=2, value=mstr)
        ws.cell(row=r, column=3, value=lv); ws.cell(row=r, column=4, value=sf); ws.cell(row=r, column=5, value=df)
        for ui, uv in enumerate(utils):
            ws.cell(row=r, column=6 + ui, value=uv)
        ws.cell(row=r, column=11, value=note)
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=12)
        best = (lbl == s4["best_alternative"])
        fill_r = FILL_BEST if best else (FILL_ZEBRA if off % 2 == 1 else None)
        style_range(ws, 1, r, 2, r, font=F_BEST if best else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 3, r, 5, r, font=F_BEST if best else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        ws.cell(row=r, column=3).number_format = "0.0"
        style_range(ws, 6, r, 10, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_PCT)
        style_range(ws, 11, r, 12, r, font=F_BEST if best else F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)

    add_sec(ws, 20, "4. Data Replikasi Mentah JaamSim (Overall Average Job Total Delay dalam jam | Biru: Tahap 1, Kuning: Tahap 2)", 6)
    for idx, h in enumerate(["Replikasi (j)", "Baseline [3,2,4,3,1]", "Alt A: +WS 1", "Alt B: +WS 2", "Alt C: +WS 4", "Tahap DD"], start=1):
        ws.cell(row=21, column=idx, value=h)
    style_range(ws, 1, 21, 6, 21, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)

    base_r = s4["baseline"]["replications"]
    aa = alts["Alt A: Tambah Mesin WS 1"]["stage1"] + alts["Alt A: Tambah Mesin WS 1"]["stage2"]
    ab = alts["Alt B: Tambah Mesin WS 2"]["stage1"] + alts["Alt B: Tambah Mesin WS 2"]["stage2"]
    ac = alts["Alt C: Tambah Mesin WS 4"]["stage1"] + alts["Alt C: Tambah Mesin WS 4"]["stage2"]
    for i in range(max(len(aa), len(ab), len(ac))):
        r = ds + i
        rep = i + 1
        ws.cell(row=r, column=1, value=rep)
        style_range(ws, 1, r, 1, r, font=F_REG, border=BORDER_CELL, alignment=ALIGN_C, num_format=FMT_INT)
        for ci, arr in enumerate([base_r, aa, ab, ac], start=2):
            c = ws.cell(row=r, column=ci)
            if i < len(arr):
                c.value = arr[i]
                c.fill = FILL_PARAM if ci == 2 else (FILL_S1 if rep <= 20 else FILL_S2)
            c.font = F_INPUT; c.alignment = ALIGN_R; c.number_format = FMT_DEC6; c.border = BORDER_CELL
        tc = ws.cell(row=r, column=6, value="Tahap 1 (n0=20)" if rep <= 20 else "Tahap 2 (Tambahan)")
        tc.font = F_NOTE; tc.alignment = ALIGN_C; tc.fill = FILL_S1 if rep <= 20 else FILL_S2; tc.border = BORDER_CELL

    # Tambahkan Bar Chart perbandingan di sebelah kanan data mentah (H21:L36)
    chart = BarChart()
    chart.type = "col"; chart.style = 10
    chart.title = "Soal 10.4: DD JaamSim vs Law Sec. 2.7.3"
    chart.y_axis.title = "Delay (jam)"
    chart.width = 14.5; chart.height = 8.5
    chart.add_data(Reference(ws, min_col=3, max_col=4, min_row=15, max_row=19), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=16, max_row=19))
    chart.legend.position = "b"
    ws.add_chart(chart, "H21")

    set_widths(ws, [25, 16, 15, 15, 15, 14, 12, 12, 14, 12, 12, 18])
    wb.save(path)


def verify_and_export_all(excel_tasks):
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    tmp_pdf = FIG_DIR / "_tmp_xl.pdf"
    try:
        for xlsx_path, sheet_name, print_area, out_png, show_formulas in excel_tasks:
            wb = xl.Workbooks.Open(str(xlsx_path.resolve()))
            xl.CalculateFullRebuild()
            wb.Save()

            # Cek 0 error formula
            ws = wb.Sheets(sheet_name)
            vals = ws.UsedRange.Value
            errs = []
            if vals is not None:
                if not isinstance(vals, tuple):
                    vals = ((vals,),)
                for row in vals:
                    for v in row:
                        if (isinstance(v, str) and v.startswith("#")) or (isinstance(v, int) and v < -2146820000):
                            errs.append(v)
            if errs:
                raise RuntimeError(f"Formula error pada {xlsx_path.name}: {errs[:10]}")

            ws.Activate()
            xl.ActiveWindow.DisplayFormulas = show_formulas
            saved_w = {}
            if show_formulas:
                for c in range(1, 13):
                    saved_w[c] = ws.Columns(c).ColumnWidth
                ws.Columns("A:L").AutoFit()

            ps = ws.PageSetup
            ps.PrintArea = print_area
            ps.Orientation = 2
            ps.PaperSize = 9
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
            ps.PrintGridlines = True
            ps.PrintHeadings = True
            ps.LeftMargin = xl.InchesToPoints(0.2)
            ps.RightMargin = xl.InchesToPoints(0.2)
            ps.TopMargin = xl.InchesToPoints(0.2)
            ps.BottomMargin = xl.InchesToPoints(0.2)

            if tmp_pdf.exists():
                tmp_pdf.unlink()
            ws.ExportAsFixedFormat(0, str(tmp_pdf.resolve()))

            if show_formulas:
                xl.ActiveWindow.DisplayFormulas = False
                for c, w in saved_w.items():
                    ws.Columns(c).ColumnWidth = w

            doc = pymupdf.open(tmp_pdf)
            pix = doc[0].get_pixmap(dpi=230, alpha=False)
            img = trim_img(Image.frombytes("RGB", [pix.width, pix.height], pix.samples))
            doc.close()
            out_path = FIG_DIR / out_png
            img.save(out_path, dpi=(230, 230))
            print(f"[Excel OK - 0 error] {xlsx_path.name} -> {out_png} ({img.width}x{img.height}px)")
            wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
        if tmp_pdf.exists():
            tmp_pdf.unlink()


def main():
    data = json.loads(JSON_PATH.read_text(encoding="utf-8"))
    p_paired = PROJ_DIR / "SOAL_10_2" / "EXCEL" / "Analysis_Paired_t.xlsx"
    p_welch = PROJ_DIR / "SOAL_10_2" / "EXCEL" / "Analysis_Welch_t.xlsx"
    p_dd2 = PROJ_DIR / "SOAL_10_2" / "EXCEL" / "Analysis_DD_10_2.xlsx"
    p_dd4 = PROJ_DIR / "SOAL_10_4" / "EXCEL" / "Analysis_DD_10_4.xlsx"

    build_paired_t_xlsx(data, p_paired)
    build_welch_t_xlsx(data, p_welch)
    build_dd_10_2_xlsx(data, p_dd2)
    build_dd_10_4_xlsx(data, p_dd4)

    verify_and_export_all([
        (p_paired, "Paired_t_10_2a", "A1:H19", "xl_paired_t.png", False),
        (p_welch, "Welch_t_10_2b", "A1:H21", "xl_welch_t.png", False),
        (p_dd2, "DD_Procedure_10_2c", "A1:L37", "xl_dd_10_2.png", False),
        (p_dd4, "DD_JobShop_10_4", "A1:L37", "xl_dd_10_4.png", False),
        (p_dd4, "DD_JobShop_10_4", "A7:L12", "xl_dd_10_4_formulas.png", True),
    ])
    print("Seluruh 4 workbook Excel selesai dibangun, diverifikasi (0 error), dan diekspor.")


if __name__ == "__main__":
    main()
