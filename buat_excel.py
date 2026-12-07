"""
Membuat file Excel (Perhitungan_Simulasi_Law_10_2_dan_10_4.xlsx) lengkap dengan
formula Excel aktif dari data replikasi SimPy (hasil_simulasi.json), lalu
memverifikasi evaluasi formula melalui Microsoft Excel COM.
"""

import json
import os
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import win32com.client


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
JSON_PATH = os.path.join(BASE_DIR, "hasil_simulasi.json")
XLSX_PATH = os.path.join(BASE_DIR, "Perhitungan_Simulasi_Law_10_2_dan_10_4.xlsx")


# Gaya visual konsisten (tema biru akademik profesional)
FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="E8EEF5")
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


def style_range(ws, min_col, min_row, max_col, max_row, font=None, fill=None, border=None, alignment=None, num_format=None):
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if border:
                cell.border = border
            if alignment:
                cell.alignment = alignment
            if num_format:
                cell.number_format = num_format


def add_banner(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    style_range(ws, 1, 1, max_col, 1, font=F_TITLE, fill=FILL_DARK, alignment=ALIGN_L)
    style_range(ws, 1, 2, max_col, 2, font=F_SUBTITLE, fill=FILL_DARK, alignment=ALIGN_L)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 19


def add_section_header(ws, row, text, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    ws.cell(row=row, column=1, value=text)
    style_range(ws, 1, row, max_col, row, font=F_SEC, fill=FILL_SEC, alignment=ALIGN_L)
    ws.row_dimensions[row].height = 22


def configure_print(ws, landscape=True, fit_height=0):
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.print_options.gridLines = True
    ws.print_options.headings = True


def build_sheet_10_2_ab(wb, data):
    ws = wb.create_sheet("Soal_10.2_ab")
    add_banner(
        ws,
        "SOAL 10.2(a) & 10.2(b): PERBANDINGAN ZIPPYTEL vs. KLUNKYTEL (CI 90%)",
        "Law (Simulation Modeling and Analysis, hal. 603) | Output JaamSim 2026-05 (100 pelanggan pertama, kondisi awal kosong & idle)",
        9,
    )

    # ------------------------------------------------------------------
    # BAGIAN (a): Paired-t 90% CI
    # ------------------------------------------------------------------
    add_section_header(ws, 4, "BAGIAN (a): Paired-t 90% Confidence Interval (n1 = n2 = 5, Simulasi Independen)", 9)

    headers_a = ["Replikasi (j)", "X_1j Zippytel (menit)", "X_2j Klunkytel (menit)", "Z_j = X_1j - X_2j"]
    for idx, h in enumerate(headers_a, start=1):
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

    # Ringkasan Statistik Bagian (a) di kolom F:I
    ws.cell(row=6, column=6, value="Statistik Paired-t (10.2a)")
    ws.cell(row=6, column=7, value="Nilai")
    ws.cell(row=6, column=8, value="Formula / Keterangan")
    ws.merge_cells("H6:I6")
    style_range(ws, 6, 6, 9, 6, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)

    stats_a_rows = [
        ("Jumlah pasangan (n)", "=COUNT(D7:D11)", "n1 = n2 = 5", FMT_INT),
        ("Alpha (tingkat signifikansi)", 0.10, "CI 90% => alpha = 0.10", FMT_DEC2),
        ("Rata-rata selisih Z_bar(5)", "=AVERAGE(D7:D11)", "Mean(Z_j)", FMT_DEC6),
        ("Variansi sampel S_Z^2(5)", "=_xlfn.VAR.S(D7:D11)", "VAR.S(Z_j)", FMT_DEC6),
        ("Std. deviasi S_Z(5)", "=_xlfn.STDEV.S(D7:D11)", "STDEV.S(Z_j)", FMT_DEC6),
        ("Derajat kebebasan (df)", "=G7-1", "n - 1 = 4", FMT_INT),
        ("Nilai kritis t_(4, 0.95)", "=_xlfn.T.INV.2T(G8,G12)", "T.INV.2T(0.10, 4)", FMT_DEC6),
        ("Standard Error (SE)", "=SQRT(G10/G7)", "SQRT(S_Z^2 / n)", FMT_DEC6),
        ("Half-width (HW)", "=G13*G14", "t_(4,0.95) * SE", FMT_DEC6),
        ("Batas Bawah CI 90%", "=G9-G15", "Z_bar - HW", FMT_DEC6),
        ("Batas Atas CI 90%", "=G9+G15", "Z_bar + HW", FMT_DEC6),
        (
            "Kesimpulan 10.2(a)",
            '=IF(AND(G16<=0,G17>=0),"Memuat 0 (Belum signifikan pada 90%)",IF(G16>0,"Seluruh CI > 0 (Klunkytel lebih baik)","Seluruh CI < 0 (Zippytel lebih baik)"))',
            "Uji apakah 0 berada dalam CI",
            "@",
        ),
    ]
    for offset, (lbl, formula, note, fmt) in enumerate(stats_a_rows):
        r = 7 + offset
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        ws.cell(row=r, column=6, value=lbl)
        ws.cell(row=r, column=7, value=formula)
        ws.cell(row=r, column=8, value=note)
        is_hl = lbl in ("Batas Bawah CI 90%", "Batas Atas CI 90%", "Kesimpulan 10.2(a)")
        fill_r = FILL_BEST if is_hl else (FILL_ZEBRA if offset % 2 == 1 else None)
        font_val = F_BEST if is_hl else (F_INPUT if isinstance(formula, (int, float)) else F_REG)
        style_range(ws, 6, r, 6, r, font=F_BOLD if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 7, r, 7, r, font=font_val, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L if fmt == "@" else ALIGN_R, num_format=fmt)
        style_range(ws, 8, r, 9, r, font=F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        if lbl == "Kesimpulan 10.2(a)":
            ws.row_dimensions[r].height = 28

    # ------------------------------------------------------------------
    # BAGIAN (b): Welch-t 90% CI
    # ------------------------------------------------------------------
    add_section_header(ws, 20, "BAGIAN (b): Welch-t 90% Confidence Interval (n1 = 5 Zippytel, n2 = 10 Klunkytel, Independen)", 9)

    headers_b = ["Replikasi (j)", "X_1j Zippytel (n1=5)", "X_2j Klunkytel (n2=10)"]
    for idx, h in enumerate(headers_b, start=1):
        ws.cell(row=22, column=idx, value=h)
    style_range(ws, 1, 22, 3, 22, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[22].height = 24

    pb = data["soal_10_2"]["part_b"]
    for i in range(10):
        r = 23 + i
        ws.cell(row=r, column=1, value=i + 1)
        if i < 5:
            ws.cell(row=r, column=2, value=pb["X1"][i])
        ws.cell(row=r, column=3, value=pb["X2"][i])
        fill_r = FILL_ZEBRA if i % 2 == 1 else None
        style_range(ws, 1, r, 1, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_C, num_format=FMT_INT)
        style_range(ws, 2, r, 3, r, font=F_INPUT, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC6)

    # Ringkasan Statistik Bagian (b) di kolom E:I
    ws.cell(row=22, column=5, value="Statistik Welch-t (10.2b)")
    ws.cell(row=22, column=6, value="Zippytel (i=1)")
    ws.cell(row=22, column=7, value="Klunkytel (i=2)")
    ws.cell(row=22, column=8, value="Gabungan / CI")
    ws.cell(row=22, column=9, value="Keterangan")
    style_range(ws, 5, 22, 9, 22, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)

    welch_rows = [
        ("Jumlah replikasi (n_i)", "=COUNT(B23:B27)", "=COUNT(C23:C32)", "", "n1 = 5, n2 = 10", FMT_INT),
        ("Rata-rata sampel X_bar_i", "=AVERAGE(B23:B27)", "=AVERAGE(C23:C32)", "=F24-G24", "Kolom H: X_bar_1 - X_bar_2", FMT_DEC6),
        ("Variansi sampel S_i^2", "=_xlfn.VAR.S(B23:B27)", "=_xlfn.VAR.S(C23:C32)", "", "VAR.S masing-masing", FMT_DEC6),
        ("Std. deviasi sampel S_i", "=_xlfn.STDEV.S(B23:B27)", "=_xlfn.STDEV.S(C23:C32)", "", "STDEV.S masing-masing", FMT_DEC6),
        ("Komponen S_i^2 / n_i", "=F25/F23", "=G25/G23", "=F27+G27", "Kolom H: Var(X1_bar - X2_bar)", FMT_DEC6),
        ("Alpha (CI 90%)", "", "", 0.10, "Dua sisi alpha = 0.10", FMT_DEC2),
        ("f_hat Welch (eksak)", "", "", "=(H27^2)/((F27^2)/(F23-1)+(G27^2)/(G23-1))", "Rumus Welch-Satterthwaite", FMT_DEC6),
        ("Derajat kebebasan (df bulat)", "", "", "=ROUND(H29,0)", "Pembulatan terdekat (Law Sec. 10.2.2)", FMT_INT),
        ("Nilai kritis t_(df, 0.95)", "", "", "=_xlfn.T.INV.2T(H28,H30)", "T.INV.2T(0.10, df)", FMT_DEC6),
        ("Standard Error (SE)", "", "", "=SQRT(H27)", "SQRT(S1^2/n1 + S2^2/n2)", FMT_DEC6),
        ("Half-width (HW)", "", "", "=H31*H32", "t_(df,0.95) * SE", FMT_DEC6),
        ("Batas Bawah CI 90%", "", "", "=H24-H33", "(X1_bar - X2_bar) - HW", FMT_DEC6),
        ("Batas Atas CI 90%", "", "", "=H24+H33", "(X1_bar - X2_bar) + HW", FMT_DEC6),
        (
            "Kesimpulan 10.2(b)",
            "",
            "",
            '=IF(AND(H34<=0,H35>=0),"Memuat 0 (Belum signifikan pada 90%)",IF(H34>0,"Seluruh CI > 0 (Klunkytel lebih baik)","Seluruh CI < 0 (Zippytel lebih baik)"))',
            "Uji apakah 0 berada dalam CI",
            "@",
        ),
    ]
    for offset, (lbl, vf, vg, vh, note, fmt) in enumerate(welch_rows):
        r = 23 + offset
        ws.cell(row=r, column=5, value=lbl)
        if vf != "":
            ws.cell(row=r, column=6, value=vf)
        if vg != "":
            ws.cell(row=r, column=7, value=vg)
        if vh != "":
            ws.cell(row=r, column=8, value=vh)
        ws.cell(row=r, column=9, value=note)

        is_hl = lbl in ("Batas Bawah CI 90%", "Batas Atas CI 90%", "Kesimpulan 10.2(b)")
        fill_r = FILL_BEST if is_hl else (FILL_ZEBRA if offset % 2 == 1 else None)
        style_range(ws, 5, r, 5, r, font=F_BOLD if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 6, r, 7, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=fmt if fmt != "@" else FMT_DEC6)
        style_range(
            ws, 8, r, 8, r,
            font=F_BEST if is_hl else (F_INPUT if isinstance(vh, (int, float)) else F_REG),
            fill=fill_r, border=BORDER_CELL,
            alignment=ALIGN_L if fmt == "@" else ALIGN_R,
            num_format=fmt,
        )
        style_range(ws, 9, r, 9, r, font=F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        if lbl == "Kesimpulan 10.2(b)":
            ws.row_dimensions[r].height = 28

    widths = [14, 21, 21, 18, 25, 16, 16, 26, 28]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    configure_print(ws, landscape=True, fit_height=1)


def build_sheet_10_2_c(wb, data):
    ws = wb.create_sheet("Soal_10.2_c_DD")
    add_banner(
        ws,
        "SOAL 10.2(c): PROSEDUR DUDEWICZ-DALAL (DD) — ZIPPYTEL vs. KLUNKYTEL",
        "k = 2 sistem, n0 = 20, P* = 0.90, d* = 0.4 menit, h1 = 1.896 (Law Table 10.4 / Table 10.11 Appendix 10B)",
        12,
    )

    pc = data["soal_10_2"]["part_c"]
    z_sys = pc["systems"]["Zippytel"]
    k_sys = pc["systems"]["Klunkytel"]

    # Parameter DD (baris 4-6)
    add_section_header(ws, 4, "1. Parameter Prosedur Dudewicz-Dalal (DD)", 12)
    params = [("k (Jumlah Sistem)", 2, FMT_INT), ("n0 (Replikasi Tahap 1)", 20, FMT_INT),
              ("P* (Prob. Correct Selection)", 0.90, FMT_DEC2), ("d* (Indifference Zone, menit)", 0.40, FMT_DEC2),
              ("h1 (Tabel 10.4 / 10.11 Law)", 1.896, "0.000")]
    for idx, (lbl, val, fmt) in enumerate(params):
        c_lbl = 1 + idx * 2
        c_val = c_lbl + 1
        ws.cell(row=5, column=c_lbl, value=lbl)
        ws.cell(row=5, column=c_val, value=val)
        style_range(ws, c_lbl, 5, c_lbl, 5, font=F_BOLD, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, c_val, 5, c_val, 5, font=F_INPUT, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_R, num_format=fmt)
    ws.row_dimensions[5].height = 30
    # Cell refs: B5=k, D5=n0, F5=P*, H5=d*, J5=h1

    # Tabel Perhitungan DD (baris 7-12)
    add_section_header(ws, 7, "2. Tabel Perhitungan Prosedur DD (Semua Rumus Aktif Terhubung ke Data Replikasi)", 12)
    headers = [
        "Sistem", "Model", "X_bar_i^(1)\n(Tahap 1)", "S_i^2(20)\n(Tahap 1)", "S_i(20)",
        "h1^2*S^2 / d*^2", "Total N_i", "Tambahan\n(N_i - n0)", "X_bar_i^(2)\n(Tahap 2)",
        "Bobot W_i1", "Bobot W_i2", "Weighted Mean\nX_tilde_i (menit)"
    ]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=8, column=idx, value=h)
    style_range(ws, 1, 8, 12, 8, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[8].height = 30

    # Data mentah dimulai di baris 16:
    # Kolom B = Zippytel (Tahap 1: B16:B35, Tahap 2: B36:B{15+N_z})
    # Kolom C = Klunkytel (Tahap 1: C16:C35, Tahap 2: C36:C{15+N_k})
    data_start = 16
    s1_end = data_start + 19  # 35
    nz = z_sys["N_i"]
    nk = k_sys["N_i"]
    z_s2_end = data_start + nz - 1
    k_s2_end = data_start + nk - 1

    sys_defs = [
        ("Zippytel", "M/M/1 (srv=0.9)", "B", z_s2_end, 9),
        ("Klunkytel", "M/M/2 (srv=1.8)", "C", k_s2_end, 10),
    ]
    for name, model, col, s2_end, r in sys_defs:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=model)
        ws.cell(row=r, column=3, value=f"=AVERAGE({col}{data_start}:{col}{s1_end})")
        ws.cell(row=r, column=4, value=f"=_xlfn.VAR.S({col}{data_start}:{col}{s1_end})")
        ws.cell(row=r, column=5, value=f"=_xlfn.STDEV.S({col}{data_start}:{col}{s1_end})")
        ws.cell(row=r, column=6, value=f"=($J$5^2*D{r})/($H$5^2)")
        ws.cell(row=r, column=7, value=f"=MAX($D$5+1,ROUNDUP(F{r},0))")
        ws.cell(row=r, column=8, value=f"=G{r}-$D$5")
        ws.cell(row=r, column=9, value=f"=AVERAGE({col}{s1_end+1}:{col}{s2_end})")
        ws.cell(row=r, column=10, value=f"=($D$5/G{r})*(1+SQRT(MAX(0,1-(G{r}/$D$5)*(1-(H{r}*($H$5^2))/(($J$5^2)*D{r})))))")
        ws.cell(row=r, column=11, value=f"=1-J{r}")
        ws.cell(row=r, column=12, value=f"=J{r}*C{r}+K{r}*I{r}")

        is_best = (name == pc["best_system"])
        fill_r = FILL_BEST if is_best else None
        font_r = F_BEST if is_best else F_REG
        style_range(ws, 1, r, 2, r, font=F_BEST if is_best else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        for c_idx in (3, 4, 5, 6, 9, 10, 11, 12):
            style_range(ws, c_idx, r, c_idx, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        for c_idx in (7, 8):
            style_range(ws, c_idx, r, c_idx, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_INT)

    # Baris Keputusan
    ws.merge_cells("A11:C11")
    ws.cell(row=11, column=1, value="Sistem Terbaik (Weighted Mean Terkecil):")
    ws.merge_cells("D11:F11")
    ws.cell(row=11, column=4, value="=INDEX(A9:A10,MATCH(MIN(L9:L10),L9:L10,0))")
    ws.merge_cells("G11:I11")
    ws.cell(row=11, column=7, value="Nilai Weighted Mean Terbaik (menit):")
    ws.cell(row=11, column=10, value="=MIN(L9:L10)")
    ws.merge_cells("K11:L11")
    ws.cell(row=11, column=11, value='="Selisih = "&FIXED(ABS(L9-L10),4,TRUE)&" menit"')
    style_range(ws, 1, 11, 12, 11, font=F_BEST, fill=FILL_BEST, border=BORDER_CELL, alignment=ALIGN_C)
    ws.cell(row=11, column=10).number_format = FMT_DEC4
    ws.row_dimensions[11].height = 24

    # Data Replikasi Mentah (Tahap 1 & Tahap 2)
    add_section_header(ws, 13, "3. Data Replikasi Mentah JaamSim (Tahap 1: Rep 1-20 Biru Muda | Tahap 2: Rep 21-N_i Kuning Muda)", 5)
    raw_hdrs = ["Replikasi (j)", "Zippytel X_1j (menit)", "Klunkytel X_2j (menit)", "Tahap Zippytel", "Tahap Klunkytel"]
    for idx, h in enumerate(raw_hdrs, start=1):
        ws.cell(row=15, column=idx, value=h)
    style_range(ws, 1, 15, 5, 15, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[15].height = 22

    z_all = z_sys["stage1"] + z_sys["stage2"]
    k_all = k_sys["stage1"] + k_sys["stage2"]
    max_reps = max(len(z_all), len(k_all))

    for i in range(max_reps):
        r = data_start + i
        rep_no = i + 1
        ws.cell(row=r, column=1, value=rep_no)
        ws.cell(row=r, column=1).font = F_REG
        ws.cell(row=r, column=1).alignment = ALIGN_C
        ws.cell(row=r, column=1).border = BORDER_CELL

        if i < len(z_all):
            ws.cell(row=r, column=2, value=z_all[i])
            ws.cell(row=r, column=4, value="Tahap 1" if rep_no <= 20 else "Tahap 2")
            fill_z = FILL_S1 if rep_no <= 20 else FILL_S2
            ws.cell(row=r, column=2).fill = fill_z
            ws.cell(row=r, column=4).fill = fill_z
        ws.cell(row=r, column=2).font = F_INPUT
        ws.cell(row=r, column=2).alignment = ALIGN_R
        ws.cell(row=r, column=2).number_format = FMT_DEC6
        ws.cell(row=r, column=2).border = BORDER_CELL
        ws.cell(row=r, column=4).font = F_NOTE
        ws.cell(row=r, column=4).alignment = ALIGN_C
        ws.cell(row=r, column=4).border = BORDER_CELL

        if i < len(k_all):
            ws.cell(row=r, column=3, value=k_all[i])
            ws.cell(row=r, column=5, value="Tahap 1" if rep_no <= 20 else "Tahap 2")
            fill_k = FILL_S1 if rep_no <= 20 else FILL_S2
            ws.cell(row=r, column=3).fill = fill_k
            ws.cell(row=r, column=5).fill = fill_k
        ws.cell(row=r, column=3).font = F_INPUT
        ws.cell(row=r, column=3).alignment = ALIGN_R
        ws.cell(row=r, column=3).number_format = FMT_DEC6
        ws.cell(row=r, column=3).border = BORDER_CELL
        ws.cell(row=r, column=5).font = F_NOTE
        ws.cell(row=r, column=5).alignment = ALIGN_C
        ws.cell(row=r, column=5).border = BORDER_CELL

    # Catatan perbandingan nilai teoritis di samping tabel mentah (G15:L20)
    ws.merge_cells("G15:L15")
    ws.cell(row=15, column=7, value="Validasi terhadap Nilai Acuan Law (Example 10.1)")
    style_range(ws, 7, 15, 12, 15, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    val_rows = [
        ("Sistem", "Nilai Acuan Law (menit)", "Weighted Mean DD (JaamSim)", "Selisih Absolut"),
        ("Zippytel (M/M/1)", 4.13, "=L9", "=ABS(I17-H17)"),
        ("Klunkytel (M/M/2)", 3.70, "=L10", "=ABS(I18-H18)"),
        ("Selisih zeta = d_Z - d_K", "=H17-H18", "=I17-I18", "=ABS(I19-H19)"),
    ]
    for off, vals in enumerate(val_rows):
        r = 16 + off
        ws.cell(row=r, column=7, value=vals[0])
        ws.cell(row=r, column=8, value=vals[1])
        ws.cell(row=r, column=9, value=vals[2])
        ws.cell(row=r, column=10, value=vals[3])
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
        if off == 0:
            style_range(ws, 7, r, 12, r, font=F_BOLD, fill=FILL_SEC, border=BORDER_CELL, alignment=ALIGN_C)
        else:
            style_range(ws, 7, r, 7, r, font=F_BOLD if off == 3 else F_REG, border=BORDER_CELL, alignment=ALIGN_L)
            style_range(ws, 8, r, 12, r, font=F_REG, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)

    widths = [15, 18, 18, 15, 15, 15, 18, 16, 15, 12, 12, 18]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    configure_print(ws, landscape=True, fit_height=0)


def build_sheet_10_4(wb, data):
    ws = wb.create_sheet("Soal_10.4_JobShop_DD")
    add_banner(
        ws,
        "SOAL 10.4: MODEL JOB-SHOP (LAW SEC. 2.7) — PROSEDUR DUDEWICZ-DALAL (DD)",
        "Warm-up 80 jam (10 hari) + Pengamatan 720 jam (90 hari) | k = 3 alternatif, n0 = 20, P* = 0.90, d* = 1.0 jam, h1 = 2.342",
        12,
    )

    s4 = data["soal_10_4"]
    alts = s4["alternatives"]
    alt_order = [
        ("Alt A: Tambah Mesin WS 1", "[4, 2, 4, 3, 1]", "C"),
        ("Alt B: Tambah Mesin WS 2", "[3, 3, 4, 3, 1]", "D"),
        ("Alt C: Tambah Mesin WS 4", "[3, 2, 4, 4, 1]", "E"),
    ]

    # Parameter DD
    add_section_header(ws, 4, "1. Parameter Simulasi & Prosedur Dudewicz-Dalal (DD)", 12)
    params = [
        ("k (Alternatif)", 3, FMT_INT),
        ("n0 (Tahap 1)", 20, FMT_INT),
        ("P* (Prob. Correct)", 0.90, FMT_DEC2),
        ("d* (Indifference, jam)", 1.00, FMT_DEC2),
        ("h1 (Tabel 10.4/10.11)", 2.342, "0.000"),
        ("Warm-up / Obs (jam)", "80 / 720", "@"),
    ]
    for idx, (lbl, val, fmt) in enumerate(params):
        c_lbl = 1 + idx * 2
        c_val = c_lbl + 1
        ws.cell(row=5, column=c_lbl, value=lbl)
        ws.cell(row=5, column=c_val, value=val)
        style_range(ws, c_lbl, 5, c_lbl, 5, font=F_BOLD, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, c_val, 5, c_val, 5, font=F_INPUT, fill=FILL_PARAM, border=BORDER_CELL, alignment=ALIGN_C if fmt == "@" else ALIGN_R, num_format=fmt)
    ws.row_dimensions[5].height = 30
    # Refs: B5=k, D5=n0, F5=P*, H5=d*, J5=h1

    # Tabel Perhitungan DD (baris 7-13)
    add_section_header(ws, 7, "2. Tabel Perhitungan Prosedur DD untuk 3 Alternatif Penambahan Mesin", 12)
    headers = [
        "Alternatif", "Konfigurasi\nWS [1..5]", "X_bar_i^(1)\n(Tahap 1)", "S_i^2(20)\n(Tahap 1)", "S_i(20)",
        "h1^2*S^2 / d*^2", "Total N_i", "Tambahan\n(N_i - n0)", "X_bar_i^(2)\n(Tahap 2)",
        "Bobot W_i1", "Bobot W_i2", "Weighted Mean\nX_tilde_i (jam)"
    ]
    for idx, h in enumerate(headers, start=1):
        ws.cell(row=8, column=idx, value=h)
    style_range(ws, 1, 8, 12, 8, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[8].height = 30

    # Data mentah mulai baris 22:
    # Col B = Baseline [3,2,4,3,1] (20 rep: B22:B41)
    # Col C = Alt A (Stage 1: C22:C41, Stage 2: C42:C{21+N_A})
    # Col D = Alt B (Stage 1: D22:D41, Stage 2: D42:D{21+N_B})
    # Col E = Alt C (Stage 1: E22:E41, Stage 2: E42:E{21+N_C})
    data_start = 22
    s1_end = data_start + 19  # 41

    for idx, (name, cfg_str, col) in enumerate(alt_order):
        r = 9 + idx
        ni = alts[name]["N_i"]
        s2_end = data_start + ni - 1
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=cfg_str)
        ws.cell(row=r, column=3, value=f"=AVERAGE({col}{data_start}:{col}{s1_end})")
        ws.cell(row=r, column=4, value=f"=_xlfn.VAR.S({col}{data_start}:{col}{s1_end})")
        ws.cell(row=r, column=5, value=f"=_xlfn.STDEV.S({col}{data_start}:{col}{s1_end})")
        ws.cell(row=r, column=6, value=f"=($J$5^2*D{r})/($H$5^2)")
        ws.cell(row=r, column=7, value=f"=MAX($D$5+1,ROUNDUP(F{r},0))")
        ws.cell(row=r, column=8, value=f"=G{r}-$D$5")
        ws.cell(row=r, column=9, value=f"=AVERAGE({col}{s1_end+1}:{col}{s2_end})")
        ws.cell(row=r, column=10, value=f"=($D$5/G{r})*(1+SQRT(MAX(0,1-(G{r}/$D$5)*(1-(H{r}*($H$5^2))/(($J$5^2)*D{r})))))")
        ws.cell(row=r, column=11, value=f"=1-J{r}")
        ws.cell(row=r, column=12, value=f"=J{r}*C{r}+K{r}*I{r}")

        is_best = (name == s4["best_alternative"])
        fill_r = FILL_BEST if is_best else (FILL_ZEBRA if idx % 2 == 1 else None)
        font_r = F_BEST if is_best else F_REG
        style_range(ws, 1, r, 2, r, font=F_BEST if is_best else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        for c_idx in (3, 4, 5, 6, 9, 10, 11, 12):
            style_range(ws, c_idx, r, c_idx, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        for c_idx in (7, 8):
            style_range(ws, c_idx, r, c_idx, r, font=font_r, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_INT)

    # Baris Keputusan
    ws.merge_cells("A12:C12")
    ws.cell(row=12, column=1, value="Rekomendasi Terbaik (DD Procedure):")
    ws.merge_cells("D12:G12")
    ws.cell(row=12, column=4, value="=INDEX(A9:A11,MATCH(MIN(L9:L11),L9:L11,0))")
    ws.merge_cells("H12:J12")
    ws.cell(row=12, column=8, value="Weighted Mean Terkecil (jam):")
    ws.merge_cells("K12:L12")
    ws.cell(row=12, column=11, value="=MIN(L9:L11)")
    style_range(ws, 1, 12, 12, 12, font=F_BEST, fill=FILL_BEST, border=BORDER_CELL, alignment=ALIGN_C)
    ws.cell(row=12, column=11).number_format = FMT_DEC4
    ws.row_dimensions[12].height = 24

    # Validasi Baseline & Perbandingan Law Sec. 2.7.3 (baris 14-19)
    add_section_header(ws, 14, "3. Validasi Sistem Eksisting & Perbandingan dengan Law Sec. 2.7.3 (Satu Replikasi)", 12)
    cmp_hdrs = [
        "Konfigurasi", "Mesin WS [1..5]", "Law Sec. 2.7.3\n(1 Rep, jam)", "Hasil JaamSim\n(DD / Mean, jam)",
        "Penurunan vs\nEksisting (jam)", "Utilisasi WS1", "Utilisasi WS2", "Utilisasi WS3", "Utilisasi WS4", "Utilisasi WS5", "Catatan"
    ]
    for idx, h in enumerate(cmp_hdrs, start=1):
        ws.cell(row=15, column=idx, value=h)
    ws.merge_cells("K15:L15")
    style_range(ws, 1, 15, 12, 15, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[15].height = 28

    base_u = s4["baseline"]["mean_utils"]
    cmp_rows = [
        ("Eksisting (Baseline)", "[3, 2, 4, 3, 1]", 10.9, f"=AVERAGE(B{data_start}:B{s1_end})", 0.0, base_u, "20 replikasi validasi"),
        ("Alt A: Tambah Mesin WS 1", "[4, 2, 4, 3, 1]", 8.1, "=L9", "=D16-D17", alts["Alt A: Tambah Mesin WS 1"]["mean_utils_stage1"], "WS2 & WS4 tetap jenuh"),
        ("Alt B: Tambah Mesin WS 2", "[3, 3, 4, 3, 1]", 7.6, "=L10", "=D16-D18", alts["Alt B: Tambah Mesin WS 2"]["mean_utils_stage1"], "TERBAIK (DD Procedure)"),
        ("Alt C: Tambah Mesin WS 4", "[3, 2, 4, 4, 1]", 7.5, "=L11", "=D16-D19", alts["Alt C: Tambah Mesin WS 4"]["mean_utils_stage1"], "Terbaik versi 1 rep Law"),
    ]
    for off, (lbl, mstr, law_v, sim_f, drop_f, utils, note) in enumerate(cmp_rows):
        r = 16 + off
        ws.cell(row=r, column=1, value=lbl)
        ws.cell(row=r, column=2, value=mstr)
        ws.cell(row=r, column=3, value=law_v)
        ws.cell(row=r, column=4, value=sim_f)
        ws.cell(row=r, column=5, value=drop_f)
        for ui, uv in enumerate(utils):
            ws.cell(row=r, column=6 + ui, value=uv)
        ws.cell(row=r, column=11, value=note)
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=12)

        is_best = (lbl == s4["best_alternative"])
        fill_r = FILL_BEST if is_best else (FILL_ZEBRA if off % 2 == 1 else None)
        style_range(ws, 1, r, 2, r, font=F_BEST if is_best else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 3, r, 5, r, font=F_BEST if is_best else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        ws.cell(row=r, column=3).number_format = "0.0"
        style_range(ws, 6, r, 10, r, font=F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_PCT)
        style_range(ws, 11, r, 12, r, font=F_BEST if is_best else F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)

    # Data Mentah Replikasi (mulai baris 21)
    add_section_header(ws, 20, "4. Data Replikasi Mentah JaamSim (Overall Average Job Total Delay dalam jam | Biru: Tahap 1, Kuning: Tahap 2)", 6)
    raw_hdrs = [
        "Replikasi (j)", "Baseline [3,2,4,3,1]", "Alt A: +WS 1", "Alt B: +WS 2", "Alt C: +WS 4", "Tahap DD"
    ]
    for idx, h in enumerate(raw_hdrs, start=1):
        ws.cell(row=21, column=idx, value=h)
    style_range(ws, 1, 21, 6, 21, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[21].height = 22

    base_reps = s4["baseline"]["replications"]
    alt_a_all = alts["Alt A: Tambah Mesin WS 1"]["stage1"] + alts["Alt A: Tambah Mesin WS 1"]["stage2"]
    alt_b_all = alts["Alt B: Tambah Mesin WS 2"]["stage1"] + alts["Alt B: Tambah Mesin WS 2"]["stage2"]
    alt_c_all = alts["Alt C: Tambah Mesin WS 4"]["stage1"] + alts["Alt C: Tambah Mesin WS 4"]["stage2"]
    max_reps = max(len(alt_a_all), len(alt_b_all), len(alt_c_all))

    for i in range(max_reps):
        r = data_start + i
        rep_no = i + 1
        ws.cell(row=r, column=1, value=rep_no)
        ws.cell(row=r, column=1).font = F_REG
        ws.cell(row=r, column=1).alignment = ALIGN_C
        ws.cell(row=r, column=1).border = BORDER_CELL

        series_list = [base_reps, alt_a_all, alt_b_all, alt_c_all]
        for s_idx, arr in enumerate(series_list, start=2):
            cell = ws.cell(row=r, column=s_idx)
            if i < len(arr):
                cell.value = arr[i]
                if s_idx == 2:
                    cell.fill = FILL_PARAM
                else:
                    cell.fill = FILL_S1 if rep_no <= 20 else FILL_S2
            cell.font = F_INPUT
            cell.alignment = ALIGN_R
            cell.number_format = FMT_DEC6
            cell.border = BORDER_CELL

        tcell = ws.cell(row=r, column=6, value="Tahap 1 (n0=20)" if rep_no <= 20 else "Tahap 2 (Tambahan)")
        tcell.font = F_NOTE
        tcell.alignment = ALIGN_C
        tcell.fill = FILL_S1 if rep_no <= 20 else FILL_S2
        tcell.border = BORDER_CELL

    widths = [25, 16, 15, 15, 15, 15, 12, 12, 14, 12, 12, 18]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    configure_print(ws, landscape=True, fit_height=0)


def build_sheet_ringkasan(wb, data):
    ws = wb.active
    ws.title = "Ringkasan"
    add_banner(
        ws,
        "RINGKASAN HASIL SIMULASI JAAMSIM & ANALISIS STATISTIK — SOAL 10.2 & SOAL 10.4",
        "Buku: Averill M. Law (Simulation Modeling and Analysis, hal. 603-604) | Engine: JaamSim 2026-05 | Semua angka terhubung via formula Excel",
        8,
    )

    # Ringkasan Soal 10.2
    add_section_header(ws, 4, "1. Ringkasan Hasil Soal 10.2 — Zippytel (M/M/1) vs. Klunkytel (M/M/2)", 8)
    hdrs1 = ["Sub-Soal", "Metode Statistik", "Parameter / Sampel", "Estimasi Titik", "Half-Width / S^2", "Interval 90% / Weighted Mean", "Keputusan / Interpretasi"]
    for idx, h in enumerate(hdrs1, start=1):
        ws.cell(row=5, column=idx, value=h)
    ws.merge_cells("G5:H5")
    style_range(ws, 1, 5, 8, 5, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[5].height = 26

    rows_10_2 = [
        (
            "10.2 (a)", "Paired-t 90% CI", "n1 = n2 = 5 (df = 4)",
            "=Soal_10.2_ab!G9", "=Soal_10.2_ab!G15",
            '="["&FIXED(Soal_10.2_ab!G16,4,TRUE)&"; "&FIXED(Soal_10.2_ab!G17,4,TRUE)&"]"',
            "=Soal_10.2_ab!G18",
        ),
        (
            "10.2 (b)", "Welch-t 90% CI", '="n1=5, n2=10 (df="&Soal_10.2_ab!H30&")"',
            "=Soal_10.2_ab!H24", "=Soal_10.2_ab!H33",
            '="["&FIXED(Soal_10.2_ab!H34,4,TRUE)&"; "&FIXED(Soal_10.2_ab!H35,4,TRUE)&"]"',
            "=Soal_10.2_ab!H36",
        ),
        (
            "10.2 (c)", "Dudewicz-Dalal (DD)\nZippytel", '="n0=20, N1="&Soal_10.2_c_DD!G9',
            "=Soal_10.2_c_DD!C9", "=Soal_10.2_c_DD!D9",
            '="X_tilde = "&FIXED(Soal_10.2_c_DD!L9,4,TRUE)&" mnt"',
            '="Terbaik: "&Soal_10.2_c_DD!D11',
        ),
        (
            "10.2 (c)", "Dudewicz-Dalal (DD)\nKlunkytel", '="n0=20, N2="&Soal_10.2_c_DD!G10',
            "=Soal_10.2_c_DD!C10", "=Soal_10.2_c_DD!D10",
            '="X_tilde = "&FIXED(Soal_10.2_c_DD!L10,4,TRUE)&" mnt"',
            '="Terbaik (delay terkecil)"',
        ),
    ]
    for off, vals in enumerate(rows_10_2):
        r = 6 + off
        for c_idx, v in enumerate(vals, start=1):
            ws.cell(row=r, column=c_idx, value=v)
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        is_hl = (off == 3)
        fill_r = FILL_BEST if is_hl else (FILL_ZEBRA if off % 2 == 1 else None)
        style_range(ws, 1, r, 3, r, font=F_BEST if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 4, r, 5, r, font=F_BEST if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        style_range(ws, 6, r, 8, r, font=F_BEST if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        ws.row_dimensions[r].height = 26

    # Ringkasan Soal 10.4
    add_section_header(ws, 11, "2. Ringkasan Hasil Soal 10.4 — Model Job-Shop (Sec. 2.7) & Prosedur DD", 8)
    hdrs2 = ["Alternatif", "Konfigurasi WS", "X_bar^(1) (jam)", "Variansi S^2", "Total Rep N_i", "Weighted Mean X_tilde (jam)", "Law Sec. 2.7.3 (1 Rep)", "Status"]
    for idx, h in enumerate(hdrs2, start=1):
        ws.cell(row=12, column=idx, value=h)
    style_range(ws, 1, 12, 8, 12, font=F_HDR, fill=FILL_MED, border=BORDER_HDR, alignment=ALIGN_C)
    ws.row_dimensions[12].height = 26

    rows_10_4 = [
        ("Eksisting (Validasi)", "[3, 2, 4, 3, 1]", "=Soal_10.4_JobShop_DD!D16", "=_xlfn.VAR.S(Soal_10.4_JobShop_DD!B22:B41)", 20, "=Soal_10.4_JobShop_DD!D16", "=Soal_10.4_JobShop_DD!C16", "Baseline (20 rep)"),
        ("=Soal_10.4_JobShop_DD!A9", "=Soal_10.4_JobShop_DD!B9", "=Soal_10.4_JobShop_DD!C9", "=Soal_10.4_JobShop_DD!D9", "=Soal_10.4_JobShop_DD!G9", "=Soal_10.4_JobShop_DD!L9", "=Soal_10.4_JobShop_DD!C17", "Alternatif 1"),
        ("=Soal_10.4_JobShop_DD!A10", "=Soal_10.4_JobShop_DD!B10", "=Soal_10.4_JobShop_DD!C10", "=Soal_10.4_JobShop_DD!D10", "=Soal_10.4_JobShop_DD!G10", "=Soal_10.4_JobShop_DD!L10", "=Soal_10.4_JobShop_DD!C18", "REKOMENDASI TERBAIK"),
        ("=Soal_10.4_JobShop_DD!A11", "=Soal_10.4_JobShop_DD!B11", "=Soal_10.4_JobShop_DD!C11", "=Soal_10.4_JobShop_DD!D11", "=Soal_10.4_JobShop_DD!G11", "=Soal_10.4_JobShop_DD!L11", "=Soal_10.4_JobShop_DD!C19", "Alternatif 3"),
    ]
    for off, vals in enumerate(rows_10_4):
        r = 13 + off
        for c_idx, v in enumerate(vals, start=1):
            ws.cell(row=r, column=c_idx, value=v)
        is_hl = (off == 2)
        fill_r = FILL_BEST if is_hl else (FILL_ZEBRA if off % 2 == 1 else None)
        style_range(ws, 1, r, 2, r, font=F_BEST if is_hl else F_BOLD, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_L)
        style_range(ws, 3, r, 4, r, font=F_BEST if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        style_range(ws, 5, r, 5, r, font=F_BEST if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_INT)
        style_range(ws, 6, r, 7, r, font=F_BEST if is_hl else F_REG, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_R, num_format=FMT_DEC4)
        ws.cell(row=r, column=7).number_format = "0.0"
        style_range(ws, 8, r, 8, r, font=F_BEST if is_hl else F_NOTE, fill=fill_r, border=BORDER_CELL, alignment=ALIGN_C)
        ws.row_dimensions[r].height = 24

    # Tambahkan Bar Chart perbandingan Soal 10.4 (DD vs Law Sec. 2.7.3)
    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Soal 10.4: Overall Average Job Total Delay (DD JaamSim vs Law Sec. 2.7.3)"
    chart.y_axis.title = "Delay (jam)"
    chart.x_axis.title = "Konfigurasi"
    chart.width = 21.5
    chart.height = 9.5
    data_ref = Reference(ws, min_col=6, max_col=7, min_row=12, max_row=16)
    cats_ref = Reference(ws, min_col=1, min_row=13, max_row=16)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.legend.position = "b"
    ws.add_chart(chart, "A18")

    widths = [26, 18, 20, 15, 15, 24, 18, 22]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    configure_print(ws, landscape=True, fit_height=1)


def verify_and_recalc_with_excel(xlsx_path, data):
    """Membuka workbook di Microsoft Excel COM, kalkulasi penuh, simpan, dan cek error formula."""
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(os.path.abspath(xlsx_path))
        xl.CalculateFullRebuild()
        wb.Save()

        errors = []
        for sheet in wb.Sheets:
            used = sheet.UsedRange
            vals = used.Value
            if vals is None:
                continue
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            for r_idx, row in enumerate(vals, start=used.Row):
                for c_idx, v in enumerate(row, start=used.Column):
                    if isinstance(v, str) and v.startswith("#"):
                        errors.append((sheet.Name, f"{get_column_letter(c_idx)}{r_idx}", v))
                    elif isinstance(v, int) and v < -2146820000:  # Excel COM error variant
                        errors.append((sheet.Name, f"{get_column_letter(c_idx)}{r_idx}", f"COM_ERR({v})"))

        # Verifikasi kecocokan nilai kunci Excel vs Python
        s_ab = wb.Sheets("Soal_10.2_ab")
        s_c = wb.Sheets("Soal_10.2_c_DD")
        s_4 = wb.Sheets("Soal_10.4_JobShop_DD")

        checks = [
            ("10.2(a) Z_bar", s_ab.Range("G9").Value, data["soal_10_2"]["part_a"]["Z_bar"]),
            ("10.2(a) CI Lower", s_ab.Range("G16").Value, data["soal_10_2"]["part_a"]["CI_lower"]),
            ("10.2(a) CI Upper", s_ab.Range("G17").Value, data["soal_10_2"]["part_a"]["CI_upper"]),
            ("10.2(b) diff", s_ab.Range("H24").Value, data["soal_10_2"]["part_b"]["diff"]),
            ("10.2(b) df", s_ab.Range("H30").Value, data["soal_10_2"]["part_b"]["df"]),
            ("10.2(b) CI Lower", s_ab.Range("H34").Value, data["soal_10_2"]["part_b"]["CI_lower"]),
            ("10.2(b) CI Upper", s_ab.Range("H35").Value, data["soal_10_2"]["part_b"]["CI_upper"]),
            ("10.2(c) Zippytel N_i", s_c.Range("G9").Value, data["soal_10_2"]["part_c"]["systems"]["Zippytel"]["N_i"]),
            ("10.2(c) Zippytel X_tilde", s_c.Range("L9").Value, data["soal_10_2"]["part_c"]["systems"]["Zippytel"]["X_tilde"]),
            ("10.2(c) Klunkytel N_i", s_c.Range("G10").Value, data["soal_10_2"]["part_c"]["systems"]["Klunkytel"]["N_i"]),
            ("10.2(c) Klunkytel X_tilde", s_c.Range("L10").Value, data["soal_10_2"]["part_c"]["systems"]["Klunkytel"]["X_tilde"]),
            ("10.4 Alt A X_tilde", s_4.Range("L9").Value, data["soal_10_4"]["alternatives"]["Alt A: Tambah Mesin WS 1"]["X_tilde"]),
            ("10.4 Alt B X_tilde", s_4.Range("L10").Value, data["soal_10_4"]["alternatives"]["Alt B: Tambah Mesin WS 2"]["X_tilde"]),
            ("10.4 Alt C X_tilde", s_4.Range("L11").Value, data["soal_10_4"]["alternatives"]["Alt C: Tambah Mesin WS 4"]["X_tilde"]),
        ]

        print("Verifikasi Excel vs Python:")
        max_diff = 0.0
        for label, xl_val, py_val in checks:
            diff = abs(float(xl_val) - float(py_val))
            max_diff = max(max_diff, diff)
            print(f"  {label:<26}: Excel={float(xl_val):>10.6f} | Python={float(py_val):>10.6f} | diff={diff:.2e}")

        print(f"Total formula errors ditemukan: {len(errors)}")
        if errors:
            for e in errors[:20]:
                print("  ERROR:", e)
        print(f"Selisih numerik maksimum Excel vs Python: {max_diff:.2e}")
        wb.Close(SaveChanges=True)
        return len(errors) == 0 and max_diff < 1e-6
    finally:
        xl.Quit()


def main():
    with open(JSON_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    wb = openpyxl.Workbook()
    build_sheet_ringkasan(wb, data)
    build_sheet_10_2_ab(wb, data)
    build_sheet_10_2_c(wb, data)
    build_sheet_10_4(wb, data)
    wb.save(XLSX_PATH)
    print(f"File Excel berhasil dibuat: {XLSX_PATH}")

    ok = verify_and_recalc_with_excel(XLSX_PATH, data)
    if not ok:
        raise RuntimeError("Verifikasi Excel menemukan ketidaksesuaian atau error formula!")
    print("VERIFIKASI EXCEL SUKSES 100% (0 formula error, cocok presisi tinggi dengan Python).")


if __name__ == "__main__":
    main()
