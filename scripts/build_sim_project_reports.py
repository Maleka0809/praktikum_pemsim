"""
Membangun seluruh laporan akademik Word (.docx) dan PDF (.pdf) sesuai
Implementation Plan (Bagian I - Bagian VI):
1. SIMULATION_PROJECT/SOAL_10_2/REPORT/Report_10_2.docx
2. SIMULATION_PROJECT/SOAL_10_4/REPORT/Report_10_4.docx
3. SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.docx
4. SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.pdf (via Microsoft Word COM
   dengan pembaruan otomatis Daftar Isi, Daftar Gambar, Daftar Tabel, dan
   verifikasi minimal 21 halaman isi utama BAB I - BAB VII).
"""

import io
import json
import os
from pathlib import Path
from PIL import Image as PILImage
import docx
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
import pymupdf
import win32com.client


BASE_DIR = Path(__file__).resolve().parent.parent
PROJ_DIR = BASE_DIR / "SIMULATION_PROJECT"
JSON_PATH = PROJ_DIR / "verified_results.json"
FIG_DIR = PROJ_DIR / "FINAL_REPORT" / "figures"

NAVY = RGBColor(0x1F, 0x4E, 0x78)
DARK_GREEN = RGBColor(0x0F, 0x51, 0x32)
CHARCOAL = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x4B, 0x55, 0x63)


def fmt_id(val, dec=4):
    return f"{val:.{dec}f}".replace(".", ",")


# ==============================================================================
# UTILITAS XML WORD (NOMOR HALAMAN, TOC, CAPTION SEQ, SHADING, BORDER)
# ==============================================================================

def set_cell_shading(cell, fill_hex):
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shd)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="BFBFBF"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="1F4E78"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1F4E78"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_field(paragraph, field_instr, font_size=11, bold=False, color=None):
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_instr} "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)
    run.font.name = "Times New Roman"
    run.font.size = Pt(font_size)
    run.bold = bold
    if color:
        run.font.color.rgb = color


def configure_page_numbering(section, fmt="decimal", start=None, suppress=False):
    section.different_first_page_header_footer = False
    footer = section.footer
    footer.is_linked_to_previous = False
    for p in list(footer.paragraphs):
        p.clear()
    if suppress:
        return
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_field(p, "PAGE", font_size=10, color=MUTED)
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))


def configure_section_margins(section):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.8)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.5)


def setup_styles(doc: Document):
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = CHARCOAL
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for lvl, sz, space_b, space_a in [(1, 14, 0, 12), (2, 12, 12, 6), (3, 12, 8, 4)]:
        st = doc.styles[f"Heading {lvl}"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = NAVY
        st.paragraph_format.space_before = Pt(space_b)
        st.paragraph_format.space_after = Pt(space_a)
        st.paragraph_format.keep_with_next = True
        if lvl == 1:
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_chapter(doc: Document, title: str, page_break=True):
    h = doc.add_heading(title, level=1)
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if page_break:
        h.paragraph_format.page_break_before = True
    return h


def add_h2(doc: Document, title: str):
    return doc.add_heading(title, level=2)


def add_h3(doc: Document, title: str):
    return doc.add_heading(title, level=3)


def add_p(doc: Document, text: str, bold_prefix: str = None, space_after: int = 6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(space_after)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(12)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    return p


def add_bullet(doc: Document, text: str, bold_prefix: str = None):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(3)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.bold = True
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(11.5)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11.5)
    return p


def add_formula(doc: Document, eq_text: str, eq_num: str = ""):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.25
    r = p.add_run(eq_text)
    r.font.name = "Cambria Math"
    r.font.size = Pt(11.5)
    r.italic = True
    if eq_num:
        rn = p.add_run(f"      ({eq_num})")
        rn.font.name = "Times New Roman"
        rn.font.size = Pt(11)
        rn.italic = False
    return p


def add_callout(doc: Document, title: str, body: str, fill_hex="EBF3FA", border_hex="1F4E78"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=100, bottom=100, left=160, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(2)
    rt = p.add_run(title + "\n")
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(11.5)
    rt.font.color.rgb = DARK_GREEN if fill_hex == "D1E7DD" else NAVY
    rb = p.add_run(body)
    rb.font.name = "Times New Roman"
    rb.font.size = Pt(11)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_caption(doc: Document, label_type: str, text: str):
    """Menambahkan caption dengan SEQ field agar otomatis masuk Daftar Gambar/Tabel Word."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.2
    if label_type == "Tabel":
        p.paragraph_format.keep_with_next = True
    r1 = p.add_run(f"{label_type} ")
    r1.bold = True; r1.font.name = "Times New Roman"; r1.font.size = Pt(10.5)
    add_field(p, f"SEQ {label_type} \\* ARABIC", font_size=10.5, bold=True)
    r2 = p.add_run(f". {text}")
    r2.font.name = "Times New Roman"; r2.font.size = Pt(10.5)
    return p


def add_styled_table(doc: Document, caption: str, headers: list, rows: list, col_aligns=None, highlight_row=None, font_size=9.5):
    add_caption(doc, "Tabel", caption)
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    for ci, h in enumerate(headers):
        c = hdr_row.cells[ci]
        set_cell_shading(c, "1F4E78")
        set_cell_margins(c, top=70, bottom=70, left=80, right=80)
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h))
        r.bold = True; r.font.name = "Times New Roman"; r.font.size = Pt(font_size)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for ri, rdata in enumerate(rows):
        row = tbl.rows[ri + 1]
        is_hl = (highlight_row is not None and ri == highlight_row)
        bg = "D1E7DD" if is_hl else ("F5F8FC" if ri % 2 == 1 else "FFFFFF")
        for ci, val in enumerate(rdata):
            c = row.cells[ci]
            set_cell_shading(c, bg)
            set_cell_margins(c, top=55, bottom=55, left=80, right=80)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = c.paragraphs[0]
            align = col_aligns[ci] if col_aligns else WD_ALIGN_PARAGRAPH.LEFT
            p.alignment = align
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"; r.font.size = Pt(font_size)
            if is_hl:
                r.bold = True
                r.font.color.rgb = DARK_GREEN

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    return tbl


def add_figure(doc: Document, img_path: Path, caption: str, width_cm=15.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    if img_path.suffix.lower() != ".png":
        buf = io.BytesIO()
        PILImage.open(img_path).convert("RGB").save(buf, format="PNG")
        buf.seek(0)
        run.add_picture(buf, width=Cm(width_cm))
    else:
        run.add_picture(str(img_path), width=Cm(width_cm))
    add_caption(doc, "Gambar", caption)


def add_code_block(doc: Document, text: str, font_size=8.5):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = tbl.cell(0, 0)
    set_cell_shading(c, "F8FAFC")
    set_cell_margins(c, top=80, bottom=80, left=120, right=120)
    tcPr = c._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'<w:left w:val="single" w:sz="12" w:space="0" w:color="1F4E78"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        f'</w:tcBorders>'
    ))
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text.strip())
    r.font.name = "Consolas"
    r.font.size = Pt(font_size)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


# ==============================================================================
# KONTEN BAB IV (SOAL 10.2) DAN BAB V (SOAL 10.4) — REUSABLE UNTUK SUB-REPORT
# ==============================================================================

def write_chapter_4_soal_10_2(doc: Document, data: dict, chapter_prefix="4", add_top_heading=True):
    s2 = data["soal_10_2"]
    pa, pb, pc = s2["part_a"], s2["part_b"], s2["part_c"]
    val = data["validation_1rep"]
    z_dd = pc["systems"]["Zippytel"]
    k_dd = pc["systems"]["Klunkytel"]

    if add_top_heading:
        add_chapter(doc, "BAB IV\nIMPLEMENTASI DAN ANALISIS SOAL 10.2", page_break=True)

    add_h2(doc, f"{chapter_prefix}.1 Deskripsi Soal 10.2, Business Process Layanan, dan Ukuran Performa")
    add_p(
        doc,
        "Dari perspektif Business Process layanan pelanggan, Soal 10.2 (Law Example 10.1, halaman 603) memodelkan proses bisnis antrean layanan telekomunikasi/pusat panggilan (call/service center) dengan dua rancangan arsitektur operasional berbeda: Zippytel dan Klunkytel. Alur proses bisnis dimulai ketika permintaan pelanggan masuk secara acak ke fasilitas layanan, menunggu dalam antrean tunggal berdisiplin First-In First-Out (FIFO) apabila seluruh server sedang sibuk, dilayani oleh server hingga transaksi selesai, lalu pelanggan meninggalkan sistem. Perbedaan arsitektur bisnis terletak pada strategi kapasitas: Zippytel mengoperasikan satu server berkecepatan tinggi (rata-rata waktu layanan 0,9 menit, M/M/1), sedangkan Klunkytel mengoperasikan dua server paralel berkecepatan separuh (masing-masing rata-rata 1,8 menit, M/M/2) yang berbagi satu antrean FIFO bersama. Kedua konfigurasi memiliki total laju kapasitas terpasang yang identik (intensitas trafik rho = 0,90), namun menghasilkan dinamika antrean dan risiko keterlambatan pelanggan yang berbeda."
    )
    add_p(
        doc,
        "Kedua sistem memulai operasi dari kondisi kosong dan seluruh server dalam keadaan menganggur (empty and idle). Ukuran performa yang dievaluasi adalah rata-rata waktu tunggu dalam antrean (average delay in queue) untuk 100 pelanggan pertama, dinotasikan d_Z(100) untuk Zippytel dan d_K(100) untuk Klunkytel, dengan selisih ekspektasi yang menjadi parameter perhatian adalah zeta = d_Z(100) - d_K(100). Waktu pelayanan tidak dimasukkan ke dalam ukuran waktu tunggu antrean."
    )
    add_p(
        doc,
        "Secara eksperimental, Soal 10.2 meminta tiga pengujian statistik yang terpisah: Bagian (a) menyusun interval kepercayaan 90% hampiran bagi zeta dengan n1 = n2 = 5 replikasi independen per sistem menggunakan pendekatan paired-t; Bagian (b) menyusun interval kepercayaan 90% hampiran dengan n1 = 5 replikasi Zippytel dan n2 = 10 replikasi Klunkytel secara independen menggunakan pendekatan Welch-t; serta Bagian (c) memilih sistem terbaik di antara k = 2 alternatif menggunakan Dudewicz-Dalal (DD) Procedure dengan n0 = 20, P* = 0,90, dan d* = 0,4 menit. Sebagai pemeriksaan kewajaran, Example 10.1 pada buku Law melaporkan nilai acuan teoritis d_Z(100) = 4,13 menit, d_K(100) = 3,70 menit, sehingga zeta = 0,43 menit (Klunkytel sedikit lebih unggul)."
    )

    add_styled_table(
        doc,
        "Spesifikasi parameter sistem Zippytel dan Klunkytel berdasarkan Example 10.1 Law.",
        ["Parameter Sistem", "Zippytel (M/M/1)", "Klunkytel (M/M/2)"],
        [
            ["Model antrean", "M/M/1", "M/M/2"],
            ["Jumlah pelanggan diukur", "100 pelanggan pertama", "100 pelanggan pertama"],
            ["Distribusi waktu antar-kedatangan", "Eksponensial (mean 1,0 menit)", "Eksponensial (mean 1,0 menit)"],
            ["Jumlah server aktif", "1 server", "2 server paralel"],
            ["Distribusi waktu pelayanan", "Eksponensial (mean 0,9 menit)", "Eksponensial (mean 1,8 menit/server)"],
            ["Intensitas trafik (rho)", "0,90", "0,90"],
            ["Disiplin antrean", "FIFO (1 antrean)", "FIFO (1 antrean bersama)"],
            ["Kondisi awal", "Kosong dan server idle", "Kosong dan kedua server idle"],
            ["Acuan teoritis Law (Ex. 10.1)", "d_Z(100) = 4,13 menit", "d_K(100) = 3,70 menit"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER],
    )

    add_h2(doc, f"{chapter_prefix}.2 Pengembangan Model Zippytel (M/M/1)")
    add_p(
        doc,
        "Model Zippytel dibangun di JaamSim 2026-05 dan disimpan sebagai berkas SOAL_10_2/MODEL/Soal_10_2_Zippytel.cfg. Aliran entitas mengikuti rantai linier sederhana EntityGenerator (ArrivalGen) -> Queue (WaitQueue, disiplin FIFO) -> Server (Zippytel_Server, kapasitas tunggal) -> EntitySink (Sink). Dua komponen ExponentialDistribution digunakan secara terpisah: ArrivalDist dengan Mean = 1.0 min untuk mengatur baik FirstArrivalTime maupun InterArrivalTime pada ArrivalGen, serta ServiceDist dengan Mean = 0.9 min untuk mengatur ServiceTime pada Zippytel_Server."
    )
    add_p(
        doc,
        "Batas penghentian 100 pelanggan diterapkan secara eksak melalui parameter ArrivalGen MaxNumber { 100 } bersama Simulation RunDuration { 100000 min }. Karena pada antrean FIFO pelanggan ke-101 tidak pernah memengaruhi waktu tunggu 100 pelanggan pertama, penghentian pembangkitan entitas pada angka 100 memastikan tepat 100 pelanggan memasuki antrean, dilayani hingga tuntas, lalu daftar kejadian menjadi kosong sehingga replikasi berakhir secara alami. Ukuran performa tiap replikasi diekstrak secara langsung melalui ekspresi JaamSim RunOutputList { { '[WaitQueue].AverageQueueTime / 1[min]' } { '[WaitQueue].NumberProcessed' } }."
    )

    add_h2(doc, f"{chapter_prefix}.3 Pengembangan Model Klunkytel (M/M/2)")
    add_p(
        doc,
        "Model Klunkytel disimpan sebagai berkas SOAL_10_2/MODEL/Soal_10_2_Klunkytel.cfg. Berbeda dari objek Server tunggal di JaamSim yang hanya melayani satu entitas pada satu waktu, sistem M/M/2 dengan satu antrean FIFO bersama dimodelkan menggunakan pola Resource-Seize-EntityDelay-Release. Aliran entitasnya adalah EntityGenerator (ArrivalGen) -> Queue (WaitQueue) -> Seize (Seize_Server) -> EntityDelay (Service_Delay) -> Release (Release_Server) -> EntitySink (Sink)."
    )
    add_p(
        doc,
        "Komponen Resource bernama Klunkytel_Servers diberi parameter Capacity { 2 } sehingga dua pelanggan dapat dilayani secara bersamaan, sementara pelanggan ketiga dan seterusnya menunggu secara FIFO di WaitQueue. Begitu salah satu dari dua unit server bebas, Seize_Server segera mengambil unit tersebut, waktu tunggu antrean tercatat secara otomatis oleh WaitQueue, kemudian entitas menjalani waktu pelayanan eksponensial dengan Mean = 1.8 min pada Service_Delay sebelum mengembalikan sumber daya melalui Release_Server. Pengaturan MaxNumber { 100 } menjamin seluruh 100 pelanggan pertama selesai diproses sebelum nilai AverageQueueTime dicatat."
    )

    add_h2(doc, f"{chapter_prefix}.4 Implementasi dan Validasi di JaamSim")
    add_p(
        doc,
        "Sebelum eksperimen penuh dijalankan, dilakukan tahap validasi terhadap kedua model menggunakan berkas pratinjau satu replikasi (Preview_1Rep_Zippytel.cfg dan Preview_1Rep_Klunkytel.cfg) dengan opsi PrintReport { TRUE }. Hasil laporan resmi .rep dan .dat dari JaamSim 2026-05 diperiksa secara menyeluruh untuk memverifikasi empat kriteria utama: (1) tepat 100 entitas dihasilkan oleh ArrivalGen dan 100 entitas keluar di Sink; (2) WaitQueue.NumberProcessed tepat bernilai 100,0 tanpa entitas tertinggal; (3) nilai AverageQueueTime berupa bilangan numerik valid dan bukan NaN; serta (4) kedua sistem menggunakan aliran RandomSeed dan GlobalSubstreamSeed yang sepenuhnya independen."
    )
    add_styled_table(
        doc,
        "Hasil uji validasi 1-replikasi JaamSim 2026-05 untuk model Zippytel dan Klunkytel (0 NaN).",
        ["Model Validasi", "Berkas Bukti (.rep / .dat)", "NumberProcessed", "AverageQueueTime (menit)", "Status Validasi"],
        [
            ["Zippytel (M/M/1)", "Zippytel_Validation_1Rep.rep", str(val["zippytel_n"]), fmt_id(val["zippytel_delay_min"], 4), "VALID (0 NaN)"],
            ["Klunkytel (M/M/2)", "Klunkytel_Validation_1Rep.rep", str(val["klunkytel_n"]), fmt_id(val["klunkytel_delay_min"], 4), "VALID (0 NaN)"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER],
    )
    add_p(
        doc,
        "Pengendalian bilangan acak lintas eksperimen dilakukan dengan menetapkan pasangan (RandomSeed, GlobalSubstreamSeed offset) yang saling lepas antara Bagian (a), Bagian (b), Tahap 1 Bagian (c), dan Tahap 2 Bagian (c). Dengan demikian tidak ada satu pun replikasi yang tumpang tindih atau menduplikasi observasi dari percobaan sebelumnya. Seluruh berkas keluaran mentah .dat tersimpan terpisah di dalam direktori SOAL_10_2/OUTPUT/Part_A_Paired_t, Part_B_Welch_t, dan Part_C_DD."
    )

    add_h2(doc, f"{chapter_prefix}.5 Eksperimen Bagian (a): Paired-t 90% Confidence Interval")
    add_p(
        doc,
        "Pada Bagian (a), dijalankan n1 = 5 replikasi independen untuk Zippytel (seed 101/102, offset +100) dan n2 = 5 replikasi independen untuk Klunkytel (seed 201/202, offset +200). Sesuai catatan metodologis pada Implementation Plan, meskipun soal mensyaratkan kedua simulasi dijalankan secara independen, soal secara eksplisit meminta konstruksi interval kepercayaan menggunakan pendekatan paired-t. Oleh karena itu, pasangan Z_j = X_1j - X_2j dibentuk berdasarkan indeks replikasi j = 1, 2, 3, 4, 5 tanpa mengklaim penggunaan Common Random Numbers (CRN). Dengan derajat kebebasan df = 5 - 1 = 4 dan tingkat kepercayaan 90% (alpha = 0,10), nilai kritis t adalah t_(4; 0,95) = 2,131847."
    )
    add_formula(doc, "CI_90%(zeta) = Z_bar(5) +/- t_(4; 0,95) * sqrt(S_Z^2(5) / 5)", "4.1")

    rows_a = [
        [str(i + 1), fmt_id(pa["X1"][i], 6), fmt_id(pa["X2"][i], 6), fmt_id(pa["Z"][i], 6)]
        for i in range(5)
    ] + [
        ["Rata-rata", fmt_id(sum(pa["X1"]) / 5, 6), fmt_id(sum(pa["X2"]) / 5, 6), fmt_id(pa["Z_bar"], 6)],
        ["Variansi S^2", "-", "-", fmt_id(pa["S2_Z"], 6)],
        ["Std. Deviasi S", "-", "-", fmt_id(pa["S_Z"], 6)],
        ["SE & HW (df=4)", f"t = {fmt_id(pa['t_crit'], 6)}", f"SE = {fmt_id(pa['SE'], 6)}", f"HW = {fmt_id(pa['half_width'], 6)}"],
        ["CI 90% untuk zeta", "Batas Bawah:", fmt_id(pa["CI_lower"], 6), f"Batas Atas: {fmt_id(pa['CI_upper'], 6)}"],
    ]
    add_styled_table(
        doc,
        "Data 5 replikasi independen JaamSim dan perhitungan Paired-t 90% CI Soal 10.2(a).",
        ["Replikasi (j)", "X_1j Zippytel (menit)", "X_2j Klunkytel (menit)", "Z_j = X_1j - X_2j (menit)"],
        rows_a,
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        highlight_row=len(rows_a) - 1,
    )
    add_figure(doc, FIG_DIR / "xl_paired_t.png", "Perhitungan aktif Paired-t 90% Confidence Interval pada workbook Analysis_Paired_t.xlsx.", width_cm=15.0)
    add_p(
        doc,
        f"Hasil perhitungan menunjukkan Z_bar(5) = {fmt_id(pa['Z_bar'], 4)} menit dengan variansi selisih S_Z^2(5) = {fmt_id(pa['S2_Z'], 4)} dan half-width sebesar {fmt_id(pa['half_width'], 4)} menit, sehingga diperoleh CI 90% = [{fmt_id(pa['CI_lower'], 4)}; {fmt_id(pa['CI_upper'], 4)}] menit. Karena nilai 0 berada di dalam interval tersebut, data 5 replikasi independen belum memberikan bukti statistik yang signifikan pada taraf kepercayaan 90% untuk menyatakan perbedaan performa antara Zippytel dan Klunkytel. Meski nilai teoritis Law (zeta = 0,43 menit) tercakup di dalam interval, lebar interval sebesar {fmt_id(pa['CI_upper'] - pa['CI_lower'], 4)} menit mencerminkan tingginya variabilitas sampel kecil pada sistem antrean berutilisasi 90%."
    )

    add_h2(doc, f"{chapter_prefix}.6 Eksperimen Bagian (b): Welch-t 90% Confidence Interval")
    add_p(
        doc,
        "Pada Bagian (b), dijalankan sampel independen baru yang sepenuhnya terpisah dari Bagian (a), terdiri atas n1 = 5 replikasi Zippytel (seed 111/112, offset +300) dan n2 = 10 replikasi Klunkytel (seed 211/212, offset +400). Karena ukuran sampel kedua sistem tidak sama dan variansi populasi tidak diasumsikan identik, digunakan pendekatan modified two-sample-t (Welch-t) sebagaimana diuraikan dalam Law Section 10.2.2, dengan derajat kebebasan Welch-Satterthwaite f_hat dibulatkan ke bilangan bulat terdekat."
    )
    add_formula(doc, "f_hat = (S1^2/5 + S2^2/10)^2 / [ (S1^2/5)^2/4 + (S2^2/10)^2/9 ]", "4.2")

    rows_b = []
    for i in range(10):
        x1s = fmt_id(pb["X1"][i], 6) if i < 5 else "-"
        x2s = fmt_id(pb["X2"][i], 6)
        rows_b.append([str(i + 1), x1s, x2s])
    rows_b += [
        ["Rata-rata X_bar", fmt_id(pb["X1_bar"], 6), fmt_id(pb["X2_bar"], 6)],
        ["Variansi S^2", fmt_id(pb["S2_1"], 6), fmt_id(pb["S2_2"], 6)],
        ["Selisih & f_hat", f"diff = {fmt_id(pb['diff'], 6)}", f"f_hat = {fmt_id(pb['f_hat_exact'], 4)} -> df = {pb['df']}"],
        ["t_kritis & HW", f"t_(9;0,95) = {fmt_id(pb['t_crit'], 6)}", f"SE = {fmt_id(pb['SE'], 4)}, HW = {fmt_id(pb['half_width'], 4)}"],
        ["CI 90% untuk zeta", f"Batas Bawah: {fmt_id(pb['CI_lower'], 6)}", f"Batas Atas: {fmt_id(pb['CI_upper'], 6)}"],
    ]
    add_styled_table(
        doc,
        "Data replikasi independen (n1=5, n2=10) dan hasil Welch-t 90% CI Soal 10.2(b).",
        ["Replikasi (j)", "Zippytel X_1j (n1 = 5)", "Klunkytel X_2j (n2 = 10)"],
        rows_b,
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        highlight_row=len(rows_b) - 1,
    )
    add_figure(doc, FIG_DIR / "xl_welch_t.png", "Perhitungan aktif Welch-t 90% Confidence Interval pada workbook Analysis_Welch_t.xlsx.", width_cm=15.0)
    add_p(
        doc,
        f"Diperoleh estimasi titik selisih X_bar_1 - X_bar_2 = {fmt_id(pb['diff'], 4)} menit, f_hat eksak = {fmt_id(pb['f_hat_exact'], 4)} yang dibulatkan menjadi df = {pb['df']}, t_(9; 0,95) = {fmt_id(pb['t_crit'], 6)}, standard error SE = {fmt_id(pb['SE'], 4)} menit, dan half-width HW = {fmt_id(pb['half_width'], 4)} menit. Interval kepercayaan 90% yang dihasilkan adalah [{fmt_id(pb['CI_lower'], 4)}; {fmt_id(pb['CI_upper'], 4)}] menit. Sama seperti Bagian (a), interval ini memuat nilai 0 (dan mencakup nilai acuan 0,43 menit), sehingga belum cukup bukti statistik pada tingkat 90%. Bahkan pada sampel ini rata-rata Klunkytel kebetulan sedikit lebih besar dari Zippytel akibat munculnya dua replikasi berdelay ekstrem (9,39 dan 10,82 menit), menegaskan bahwa sampel kecil mudah menyesatkan arah estimasi titik."
    )

    add_h2(doc, f"{chapter_prefix}.7 Eksperimen Bagian (c): DD Procedure")
    add_p(
        doc,
        "Untuk mengatasi ketidakpastian sampel kecil, Bagian (c) menerapkan Dudewicz-Dalal (DD) Procedure dari Law Section 10.4.1 dengan k = 2 sistem, n0 = 20 replikasi pilot awal per sistem, probabilitas seleksi benar P* = 0,90, dan parameter indifference zone d* = 0,40 menit. Dari Tabel 10.4 / Tabel 10.11 Appendix 10B buku Law untuk (k = 2, P* = 0,90, n0 = 20) diperoleh konstanta kritis h1 = 1,896. Pada Tahap 1, JaamSim menjalankan 20 replikasi pilot independen untuk masing-masing sistem, menghasilkan S_1^2 = 5,8888 (Zippytel) dan S_2^2 = 2,8663 (Klunkytel). Dari variansi tersebut dihitung kebutuhan total replikasi N_1 = max{21, ceil(1,896^2 * 5,8888 / 0,4^2)} = 133 replikasi (+113 tambahan) untuk Zippytel dan N_2 = max{21, ceil(1,896^2 * 2,8663 / 0,4^2)} = 65 replikasi (+45 tambahan) untuk Klunkytel."
    )
    add_p(
        doc,
        "Pada Tahap 2, dijalankan 113 replikasi tambahan independen bagi Zippytel (seed offset +5000) dan 45 replikasi tambahan independen bagi Klunkytel (seed offset +6000). Selanjutnya bobot W_i1 dan W_i2 dihitung menggunakan persamaan DD sehingga diperoleh weighted sample mean X_tilde_i(N_i) seperti dirangkum pada tabel berikut."
    )
    add_styled_table(
        doc,
        "Ringkasan perhitungan Dudewicz-Dalal Procedure (Soal 10.2c, h1 = 1,896, d* = 0,40 menit).",
        ["Sistem", "X_bar^(1)", "S_i^2(20)", "N_i", "+Tambahan", "X_bar^(2)", "W_i1", "W_i2", "X_tilde (mnt)"],
        [
            ["Zippytel (M/M/1)", fmt_id(z_dd["X_bar_1"], 4), fmt_id(z_dd["S2_1"], 4), str(z_dd["N_i"]), str(z_dd["N_add"]), fmt_id(z_dd["X_bar_2"], 4), fmt_id(z_dd["W_i1"], 4), fmt_id(z_dd["W_i2"], 4), fmt_id(z_dd["X_tilde"], 4)],
            ["Klunkytel (M/M/2)", fmt_id(k_dd["X_bar_1"], 4), fmt_id(k_dd["S2_1"], 4), str(k_dd["N_i"]), str(k_dd["N_add"]), fmt_id(k_dd["X_bar_2"], 4), fmt_id(k_dd["W_i1"], 4), fmt_id(k_dd["W_i2"], 4), fmt_id(k_dd["X_tilde"], 4)],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 8,
        highlight_row=1,
        font_size=9.0,
    )
    add_figure(doc, FIG_DIR / "xl_dd_10_2.png", "Perhitungan aktif Prosedur Dudewicz-Dalal Soal 10.2(c) dan validasi acuan Law pada Analysis_DD_10_2.xlsx.", width_cm=15.4)
    add_figure(doc, FIG_DIR / "grafik_soal_10_2.png", "Visualisasi hasil Soal 10.2: CI 90% Paired-t dan Welch-t (kiri) serta perbandingan Prosedur DD terhadap nilai acuan Law Example 10.1 (kanan).", width_cm=15.0)

    add_h2(doc, f"{chapter_prefix}.8 Interpretasi dan Kesimpulan Soal 10.2")
    diff_dd2 = abs(z_dd["X_tilde"] - k_dd["X_tilde"])
    add_callout(
        doc,
        "Kesimpulan dan Catatan Kritis Indifference Zone — Soal 10.2",
        f"Berdasarkan kriteria pemilihan Prosedur DD (meminimalkan rata-rata waktu tunggu antrean), kandidat terpilih adalah Klunkytel (M/M/2) dengan weighted sample mean X_tilde_2(65) = {fmt_id(k_dd['X_tilde'], 4)} menit dibandingkan Zippytel X_tilde_1(133) = {fmt_id(z_dd['X_tilde'], 4)} menit. Kedua estimasi ini sangat dekat dengan nilai acuan teoritis Example 10.1 Law (3,70 menit dan 4,13 menit). Meskipun demikian, selisih weighted mean yang teramati sebesar {fmt_id(diff_dd2, 4)} menit masih lebih kecil daripada parameter indifference zone d* = 0,40 menit. Secara statistik, kondisi ini berarti perbedaan terukur masih berada di dalam zona indiferensi (indifference zone), sehingga pemilihan Klunkytel harus ditafsirkan secara hati-hati sebagai indikasi keunggulan moderat yang konsisten dengan teori, tanpa mengklaim bahwa selisih sampel telah melampaui batas d* = 0,40 menit.",
        fill_hex="D1E7DD",
        border_hex="0F5132",
    )


def write_chapter_5_soal_10_4(doc: Document, data: dict, chapter_prefix="5", add_top_heading=True):
    s4 = data["soal_10_4"]
    base = s4["baseline"]
    alts = s4["alternatives"]
    a_dd = alts["Alt A: Tambah Mesin WS 1"]
    b_dd = alts["Alt B: Tambah Mesin WS 2"]
    c_dd = alts["Alt C: Tambah Mesin WS 4"]
    val = data["validation_1rep"]

    if add_top_heading:
        add_chapter(doc, "BAB V\nIMPLEMENTASI DAN ANALISIS SOAL 10.4", page_break=True)

    add_h2(doc, f"{chapter_prefix}.1 Deskripsi Sistem Job-Shop dan Business Process Manufaktur")
    add_p(
        doc,
        "Dari sudut pandang Business Process industri manufaktur (job-shop manufacturing), Soal 10.4 (Averill M. Law Section 2.7, halaman 604) memodelkan lantai produksi berbasis pesanan (make-to-order) yang terdiri atas lima stasiun kerja fungsional (Workstation 1 hingga Workstation 5) dengan mesin-mesin identik di tiap stasiun berkapasitas awal [3, 2, 4, 3, 1]. Alur proses bisnis manufaktur berlangsung secara end-to-end dalam lima tahap utama: (1) Penerimaan Order (Order Arrival), di mana pesanan kerja (job) masuk ke lantai produksi secara stokastik rata-rata 4 job per jam; (2) Klasifikasi Produk dan Penentuan Routing, di mana tiap job dikategorikan menjadi Type 1 (30%, 4 operasi pemesinan), Type 2 (50%, 3 operasi pemesinan), atau Type 3 (20%, 5 operasi pemesinan) sesuai spesifikasi proses produksinya; (3) Antrean dan Penjadwalan Stasiun Kerja, di mana job menuju stasiun sesuai urutan rute dan mengantre secara FIFO pada antrean bersama jika seluruh mesin di stasiun tersebut sedang sibuk; (4) Pemrosesan Multi-Tahap, di mana job memperoleh satu unit mesin, diproses selama waktu layanan acak berdistribusi 2-Erlang, melepaskan mesin, lalu berpindah ke stasiun berikutnya pada rute; serta (5) Penyelesaian Produk Jadi (Job Completion), saat job keluar dari sistem setelah operasi terakhir rampung."
    )
    add_p(
        doc,
        "Dalam proses bisnis manufaktur semacam ini, akumulasi waktu tunggu antrean (job total delay) berdampak langsung terhadap panjangnya manufacturing lead time, tingginya tingkat persediaan barang setengah jadi (Work-In-Process / WIP), serta risiko keterlambatan pengiriman ke pelanggan. Pada Section 2.7.3 (Fig. 2.46), evaluasi satu replikasi sistem eksisting mengindikasikan bahwa WS1, WS2, dan WS4 merupakan tiga stasiun paling padat (bottleneck). Manajemen hanya memiliki anggaran investasi untuk menambahkan tepat satu unit mesin baru pada salah satu dari ketiga stasiun tersebut. Tujuan eksperimen adalah menerapkan Dudewicz-Dalal (DD) Procedure (n0 = 20, P* = 0,90, d* = 1 jam) dengan ukuran performa steady-state expected overall average job total delay untuk merekomendasikan lokasi penambahan mesin terbaik, membandingkan hasilnya dengan kesimpulan satu replikasi pada akhir Section 2.7.3, serta merumuskan kebijakan keputusan (decision policy) yang lebih baik berdasarkan moral Example 10.1."
    )

    add_h2(doc, f"{chapter_prefix}.2 Parameter Kedatangan dan Jenis Job")
    add_p(
        doc,
        "Job datang ke lantai produksi mengikuti proses Poisson dengan waktu antar-kedatangan berdistribusi eksponensial berata-rata E(A) = 0,25 jam, atau setara dengan laju kedatangan rata-rata lambda = 4 job per jam. Setiap job yang datang diklasifikasikan secara independen ke dalam tiga tipe produk berdasarkan distribusi diskrit dengan probabilitas p1 = 0,30 (Type 1), p2 = 0,50 (Type 2), dan p3 = 0,20 (Type 3), yang berjumlah tepat 1,00."
    )
    add_styled_table(
        doc,
        "Kapasitas awal mesin, parameter kedatangan, dan probabilitas jenis job (Law Sec. 2.7).",
        ["Workstation", "Mesin Awal", "Jenis Job", "Probabilitas", "Rute Workstation"],
        [
            ["WS1", "3 mesin", "Type 1", "0,30", "WS3 -> WS1 -> WS2 -> WS5"],
            ["WS2", "2 mesin", "Type 2", "0,50", "WS4 -> WS1 -> WS3"],
            ["WS3", "4 mesin", "Type 3", "0,20", "WS2 -> WS5 -> WS1 -> WS4 -> WS3"],
            ["WS4", "3 mesin", "Interarrival", "Exp(0,25 jam)", "Laju rata-rata 4 job/jam"],
            ["WS5", "1 mesin", "Antrean", "FIFO bersama", "1 Resource per workstation"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
    )

    add_h2(doc, f"{chapter_prefix}.3 Routing dan Waktu Pelayanan")
    add_p(
        doc,
        "Setiap operasi pada suatu workstation memiliki waktu pelayanan acak berdistribusi 2-Erlang, yaitu jumlah dua peubah acak eksponensial independen dengan rata-rata masing-masing separuh dari mean operasi. Dalam JaamSim 2026-05, distribusi 2-Erlang dimodelkan secara eksak menggunakan GammaDistribution dengan Shape = 2 dan parameter Mean sesuai tabel berikut. Dari probabilitas tipe job dan mean layanan tiap operasi, beban kerja teoritis (offered load) serta intensitas trafik steady-state teoritis rho_k = (lambda * W_k) / m_k untuk konfigurasi baseline [3, 2, 4, 3, 1] dapat dihitung secara analitis sebagai tolok ukur validasi model."
    )
    add_styled_table(
        doc,
        "Daftar 12 operasi waktu pelayanan 2-Erlang dan perhitungan intensitas trafik teoritis baseline.",
        ["Tipe Job", "Urutan Operasi & Mean 2-Erlang (jam)", "WS", "Beban/Job (jam)", "Mesin (m_k)", "rho Teoritis"],
        [
            ["Type 1 (0,30)", "WS3 (0,50) -> WS1 (0,60) -> WS2 (0,85) -> WS5 (0,50)", "WS1", "0,720", "3", "96,0%"],
            ["Type 2 (0,50)", "WS4 (1,10) -> WS1 (0,80) -> WS3 (0,75)", "WS2", "0,495", "2", "99,0%"],
            ["Type 3 (0,20)", "WS2 (1,20) -> WS5 (0,25) -> WS1 (0,70) -> WS4 (0,90) -> WS3 (1,00)", "WS3", "0,725", "4", "72,5%"],
            ["-", "Seluruh operasi: GammaDistribution (Shape = 2)", "WS4", "0,730", "3", "97,3%"],
            ["-", "Laju kedatangan lambda = 4 job/jam", "WS5", "0,200", "1", "80,0%"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT],
        highlight_row=1,
        font_size=8.8,
    )
    add_p(
        doc,
        "Analisis beban kerja teoritis di atas memberikan wawasan sangat penting: meskipun WS1, WS2, dan WS4 seluruhnya beroperasi di atas 95%, WS2 memiliki intensitas trafik tertinggi sebesar rho_2 = 99,0% (sangat dekat dengan ambang ketidakstabilan 100%), diikuti WS4 sebesar 97,3% dan WS1 sebesar 96,0%. Pada antrean multiserver, waktu tunggu rata-rata tumbuh secara nonlinier sangat tajam saat rho mendekati 1, sehingga fluktuasi antrean pada WS2 sangat dominan memengaruhi delay total dan variansi sistem."
    )

    add_h2(doc, f"{chapter_prefix}.4 Pengembangan Model Baseline di JaamSim")
    add_p(
        doc,
        "Model baseline dibangun pada berkas SOAL_10_4/MODEL/Baseline.cfg menggunakan arsitektur router terpusat. Setiap entitas Job dilengkapi empat atribut lokal pada AttributeDefinitionList: JobType, Step, EnterQ, dan TotalDelay. Alur dimulai dari JobGen (EntityGenerator, mean 0,25 h) menuju SetJobType (Assign) yang menarik tipe job dari JobTypeDist, menginisialisasi Step = 1 dan TotalDelay = 0[h], lalu meneruskan entitas ke blok Branch bernama Router."
    )
    add_p(
        doc,
        "Blok Router mengevaluasi kombinasi (JobType, Step) untuk mengarahkan job ke salah satu dari lima baris stasiun kerja (Enter_WS1 hingga Enter_WS5) atau ke ExitBranch apabila seluruh operasi telah rampung. Pada setiap workstation k, entitas melewati rangkaian identik: Enter_WSk (mencatat waktu masuk antrean EnterQ = SimTime) -> Q_WSk (Queue FIFO) -> Seize_WSk (mengambil 1 unit dari Resource ResWSk bersama) -> Start_WSk (menambahkan durasi tunggu ke TotalDelay dan menaikkan Step) -> Srv_WSk (EntityDelay dengan distribusi 2-Erlang sesuai tipe job) -> Rel_WSk (melepaskan ResWSk dan mengembalikan entitas ke Router). Penggunaan satu Resource ResWSk per stasiun menjamin bahwa seluruh tipe job yang mengunjungi stasiun yang sama saling berbagi kapasitas mesin secara akurat."
    )

    add_h2(doc, f"{chapter_prefix}.5 Perhitungan Overall Average Job Total Delay")
    add_p(
        doc,
        "Ketika suatu job telah menyelesaikan langkah terakhir pada rutenya, Router mengalirkannya ke ExitBranch yang memilah entitas berdasarkan JobType menuju tiga blok Statistics terpisah: StatType1, StatType2, dan StatType3 (masing-masing bertipe TimeUnit dengan SampleValue = 'this.obj.TotalDelay'). Nilai TotalDelay tersebut murni merupakan akumulasi waktu tunggu antrean di seluruh workstation yang dikunjungi job tanpa memasukkan waktu pelayanan. Pada akhir setiap replikasi, JaamSim menghitung overall average job total delay sesuai definisi Law Section 2.7 melalui pembobotan probabilitas tipe job:"
    )
    add_formula(doc, "X_ij = 0,30 * D_bar_1 + 0,50 * D_bar_2 + 0,20 * D_bar_3", "5.1")
    add_p(
        doc,
        "Penggunaan rata-rata berbobot probabilitas teoritis (0,30; 0,50; 0,20) menghilangkan variabilitas proporsi sampel tipe job antar-replikasi dan sepenuhnya konsisten dengan formulasi buku Averill M. Law serta metode pembobotan yang diuraikan pada Implementation Plan Phase 10.4-3."
    )

    add_h2(doc, f"{chapter_prefix}.6 Pengaturan Warm-up dan Periode Pengamatan")
    add_p(
        doc,
        "Karena sistem job-shop dievaluasi pada kondisi steady-state sedangkan simulasi dimulai dari keadaan kosong dan menganggur, bias inisialisasi harus dihilangkan melalui periode pemanasan (warm-up). Sesuai instruksi soal (dan Prob. 2.7 Law), periode warm-up ditetapkan selama 10 hari kerja (10 x 8 jam = 80 jam) dengan mengatur Simulation InitializationDuration { 80 h }. Setelah jam ke-80, JaamSim secara otomatis mereset seluruh akumulator statistik pada StatType1..3 dan ResWS1..5 sambil mempertahankan seluruh entitas yang sedang berada di antrean dan mesin, kemudian mengumpulkan data pengamatan selama 90 hari kerja berikutnya (90 x 8 jam = 720 jam) melalui Simulation RunDuration { 720 h }. Dengan demikian total durasi setiap replikasi adalah 800 jam simulasi."
    )

    add_h2(doc, f"{chapter_prefix}.7 Validasi Baseline")
    add_p(
        doc,
        f"Validasi dilakukan dalam dua langkah. Pertama, uji 1-replikasi (Preview_1Rep_Baseline.cfg dengan PrintReport = TRUE) menghasilkan laporan Baseline_Validation_1Rep.rep yang memastikan seluruh tiga tipe job berhasil menyelesaikan rutenya tanpa deadlock Seize/Release, TotalTime statistik tepat 720,0 jam, serta nilai output valid non-NaN ({fmt_id(val['jobshop_baseline_delay_h'], 4)} jam). Kedua, dijalankan 20 replikasi independen baseline (SOAL_10_4/OUTPUT/Baseline/Baseline_20Rep.dat) untuk mengevaluasi rata-rata delay dan profil utilisasi lima workstation."
    )
    add_styled_table(
        doc,
        "Validasi model Baseline [3, 2, 4, 3, 1] (20 replikasi JaamSim) terhadap beban kerja teoritis.",
        ["Workstation", "Kapasitas Mesin", "Utilisasi Teoritis", "Utilisasi Simulasi (20 Rep)", "Selisih Absolut", "Status"],
        [
            ["WS1", "3", "96,0%", f"{fmt_id(base['mean_utils'][0]*100, 1)}%", f"{fmt_id(abs(96.0 - base['mean_utils'][0]*100), 1)}%", "Bottleneck"],
            ["WS2", "2", "99,0%", f"{fmt_id(base['mean_utils'][1]*100, 1)}%", f"{fmt_id(abs(99.0 - base['mean_utils'][1]*100), 1)}%", "Bottleneck Terberat"],
            ["WS3", "4", "72,5%", f"{fmt_id(base['mean_utils'][2]*100, 1)}%", f"{fmt_id(abs(72.5 - base['mean_utils'][2]*100), 1)}%", "Longgar"],
            ["WS4", "3", "97,3%", f"{fmt_id(base['mean_utils'][3]*100, 1)}%", f"{fmt_id(abs(97.3 - base['mean_utils'][3]*100), 1)}%", "Bottleneck"],
            ["WS5", "1", "80,0%", f"{fmt_id(base['mean_utils'][4]*100, 1)}%", f"{fmt_id(abs(80.0 - base['mean_utils'][4]*100), 1)}%", "Moderat"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER],
        highlight_row=1,
    )
    add_p(
        doc,
        f"Dari 20 replikasi validasi baseline diperoleh rata-rata overall average job total delay sebesar {fmt_id(base['mean'], 4)} jam dengan standar deviasi S = {fmt_id(base['sd'], 4)} jam (variansi S^2 = {fmt_id(base['var'], 4)}). Kesesuaian yang sangat ketat antara utilisasi simulasi dan utilisasi teoritis (selisih rata-rata di bawah 2% karena transien awal 80 jam pada antrean ber-rho sangat tinggi) membuktikan bahwa routing, distribusi 2-Erlang, mekanisme Seize/Release, dan periode warm-up pada model baseline telah tervalidasi dengan baik."
    )

    add_h2(doc, f"{chapter_prefix}.8 Pengembangan Alternatif WS1, WS2, dan WS4")
    add_p(
        doc,
        "Model baseline yang telah tervalidasi disalin menjadi tiga berkas alternatif di SOAL_10_4/MODEL/: AltA_WS1.cfg dengan konfigurasi mesin [4, 2, 4, 3, 1] (penambahan 1 mesin di WS1 menurunkan rho_1 teoritis dari 96,0% menjadi 72,0%), AltB_WS2.cfg dengan konfigurasi [3, 3, 4, 3, 1] (penambahan 1 mesin di WS2 menurunkan rho_2 teoritis dari 99,0% menjadi 66,0%), serta AltC_WS4.cfg dengan konfigurasi [3, 2, 4, 4, 1] (penambahan 1 mesin di WS4 menurunkan rho_4 teoritis dari 97,3% menjadi 73,0%). Seluruh parameter lain—laju kedatangan, probabilitas tipe job, routing, waktu pelayanan 2-Erlang, warm-up 80 jam, dan pengamatan 720 jam—dipertahankan identik, sedangkan RandomSeed dan offset GlobalSubstreamSeed dibedakan untuk menjamin independensi penuh antar-alternatif sesuai syarat Prosedur DD."
    )

    add_h2(doc, f"{chapter_prefix}.9 DD Procedure untuk Tiga Alternatif")
    add_p(
        doc,
        "Prosedur Dudewicz-Dalal (DD) dijalankan untuk k = 3 alternatif dengan n0 = 20 replikasi pilot, P* = 0,90, d* = 1,0 jam, dan konstanta kritis Tabel 10.4 / Tabel 10.11 Appendix 10B Law sebesar h1 = 2,342. Pada Tahap 1 (20 replikasi per alternatif), variansi sampel menunjukkan perbedaan mencolok: Alt A (+WS1) memiliki S_1^2 = 33,7982 (N_1 = 186, perlu +166 replikasi tambahan), Alt C (+WS4) memiliki S_3^2 = 20,0123 (N_3 = 110, perlu +90 tambahan), sedangkan Alt B (+WS2) memiliki variansi jauh lebih kecil S_2^2 = 4,0151 sehingga hanya memerlukan N_2 = 23 replikasi (+3 tambahan). Penurunan drastis variansi pada Alt B terjadi secara alamiah karena pelepasan bottleneck WS2 (rho = 99%) menghilangkan ledakan antrean acak terbesar di dalam sistem."
    )
    add_styled_table(
        doc,
        "Hasil perhitungan Prosedur Dudewicz-Dalal (Soal 10.4, k = 3, n0 = 20, P* = 0,90, d* = 1,0 jam, h1 = 2,342).",
        ["Alternatif (Mesin)", "X_bar^(1)", "S_i^2(20)", "N_i", "+Add", "X_bar^(2)", "W_i1", "W_i2", "X_tilde (jam)"],
        [
            ["Alt A: +WS1 [4,2,4,3,1]", fmt_id(a_dd["X_bar_1"], 4), fmt_id(a_dd["S2_1"], 4), str(a_dd["N_i"]), str(a_dd["N_add"]), fmt_id(a_dd["X_bar_2"], 4), fmt_id(a_dd["W_i1"], 4), fmt_id(a_dd["W_i2"], 4), fmt_id(a_dd["X_tilde"], 4)],
            ["Alt B: +WS2 [3,3,4,3,1]", fmt_id(b_dd["X_bar_1"], 4), fmt_id(b_dd["S2_1"], 4), str(b_dd["N_i"]), str(b_dd["N_add"]), fmt_id(b_dd["X_bar_2"], 4), fmt_id(b_dd["W_i1"], 4), fmt_id(b_dd["W_i2"], 4), fmt_id(b_dd["X_tilde"], 4)],
            ["Alt C: +WS4 [3,2,4,4,1]", fmt_id(c_dd["X_bar_1"], 4), fmt_id(c_dd["S2_1"], 4), str(c_dd["N_i"]), str(c_dd["N_add"]), fmt_id(c_dd["X_bar_2"], 4), fmt_id(c_dd["W_i1"], 4), fmt_id(c_dd["W_i2"], 4), fmt_id(c_dd["X_tilde"], 4)],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 8,
        highlight_row=1,
        font_size=8.8,
    )
    add_figure(doc, FIG_DIR / "xl_dd_10_4.png", "Perhitungan aktif Prosedur DD Soal 10.4, validasi baseline, dan perbandingan Law Sec. 2.7.3 pada Analysis_DD_10_4.xlsx.", width_cm=15.4)
    add_figure(doc, FIG_DIR / "xl_dd_10_4_formulas.png", "Bukti audit mode Show Formulas pada Analysis_DD_10_4.xlsx (AVERAGE, VAR.S, STDEV.S, MAX, ROUNDUP, SQRT, INDEX/MATCH).", width_cm=15.4)
    add_figure(doc, FIG_DIR / "jaamsim_cmd_asli.jpg", "Tangkapan layar Command Prompt eksekusi penuh JaamSim2026-05.exe untuk seluruh eksperimen Soal 10.2 dan Soal 10.4 (0 NaN).", width_cm=15.0)

    add_h2(doc, f"{chapter_prefix}.10 Perbandingan dengan Section 2.7.3")
    add_styled_table(
        doc,
        "Perbandingan hasil satu replikasi Law Section 2.7.3 dengan Prosedur DD multi-replikasi (JaamSim).",
        ["Konfigurasi", "Mesin WS [1..5]", "Law Sec. 2.7.3 (1 Rep)", "JaamSim DD / Baseline", "Penurunan vs Baseline", "Peringkat DD"],
        [
            ["Eksisting (Baseline)", "[3, 2, 4, 3, 1]", "10,9 jam", f"{fmt_id(base['mean'], 4)} jam (20 rep)", "0,00 jam", "Baseline"],
            ["Alt A: Tambah WS1", "[4, 2, 4, 3, 1]", "8,1 jam", f"{fmt_id(a_dd['X_tilde'], 4)} jam (N=186)", f"{fmt_id(base['mean'] - a_dd['X_tilde'], 2)} jam (17,0%)", "3"],
            ["Alt B: Tambah WS2", "[3, 3, 4, 3, 1]", "7,6 jam", f"{fmt_id(b_dd['X_tilde'], 4)} jam (N=23)", f"{fmt_id(base['mean'] - b_dd['X_tilde'], 2)} jam (35,6%)", "1 (Terbaik)"],
            ["Alt C: Tambah WS4", "[3, 2, 4, 4, 1]", "7,5 jam (Terbaik 1 rep)", f"{fmt_id(c_dd['X_tilde'], 4)} jam (N=110)", f"{fmt_id(base['mean'] - c_dd['X_tilde'], 2)} jam (25,2%)", "2"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER],
        highlight_row=2,
        font_size=8.8,
    )
    add_figure(doc, FIG_DIR / "grafik_soal_10_4.png", "Perbandingan overall average job total delay Prosedur DD JaamSim terhadap satu replikasi Law Sec. 2.7.3 (kiri) serta profil utilisasi 5 workstation (kanan).", width_cm=15.0)
    add_p(
        doc,
        "Perbandingan di atas memperlihatkan perbedaan keputusan yang sangat jelas. Pada akhir Section 2.7.3 buku Law, evaluasi satu replikasi menunjukkan penambahan mesin di WS4 (7,5 jam) unggul tipis 0,1 jam atas WS2 (7,6 jam). Karena hanya berasal dari satu kali jalan acak, Law menekankan bahwa kesimpulan tersebut belum dapat diandalkan. Melalui Prosedur DD yang menggunakan total 319 replikasi independen lintas tiga alternatif (186 + 23 + 110), peringkat tersebut berbalik secara tegas: Alt B (+WS2) unggul sebesar 1,30 jam (melampaui batas indifference zone d* = 1,0 jam) dibandingkan Alt C (+WS4) dan 2,32 jam dibandingkan Alt A (+WS1)."
    )

    add_h2(doc, f"{chapter_prefix}.11 Interpretasi dan Kesimpulan Soal 10.4")
    add_callout(
        doc,
        "Rekomendasi Final dan Peningkatan Studi (Moral Example 10.1) — Soal 10.4",
        f"Prosedur Dudewicz-Dalal merekomendasikan Alternatif B: menambahkan 1 mesin pada Stasiun Kerja 2 ([3, 3, 4, 3, 1]), yang menghasilkan weighted sample mean terendah sebesar {fmt_id(b_dd['X_tilde'], 4)} jam (turun 35,6% dari baseline {fmt_id(base['mean'], 4)} jam) sekaligus mereduksi variansi delay dari 16,57 menjadi 4,02. Selisih terhadap peringkat kedua Alt C (+WS4, {fmt_id(c_dd['X_tilde'], 4)} jam) mencapai 1,30 jam (> d* = 1,0 jam), sehingga jaminan probabilitas seleksi benar minimal P* = 0,90 terpenuhi secara kuat. Berdasarkan moral Example 10.1—bahwa keputusan dari satu replikasi sangat rentan menyesatkan akibat derau acak—studi ini dapat ditingkatkan lebih lanjut dengan: (1) mengikutsertakan seluruh k = 5 workstation ke dalam Prosedur DD tanpa menyaring kandidat dari satu replikasi awal Fig. 2.46; (2) menerapkan teknik reduksi variansi Common Random Numbers (CRN) bersama prosedur seleksi yang mendukung korelasi seperti Nelson-Matejcik; (3) melakukan uji sensitivitas terhadap nilai d* lebih ketat; serta (4) memperluas analisis ke skenario penambahan lebih dari satu mesin (misalnya +WS2 dan +WS4) yang dikaitkan dengan biaya investasi mesin.",
        fill_hex="D1E7DD",
        border_hex="0F5132",
    )


# ==============================================================================
# BUILDER COMBINED REPORT (>= 21 HALAMAN ISI UTAMA BAB I - BAB VII)
# ==============================================================================

def build_combined_report(data: dict, out_docx: Path):
    doc = Document()
    setup_styles(doc)
    configure_section_margins(doc.sections[0])
    configure_page_numbering(doc.sections[0], suppress=True)

    # ------------------------------------------------------------------
    # COVER (Halaman 1, pas 1 halaman penuh, tanpa nomor halaman)
    # ------------------------------------------------------------------
    doc.add_paragraph().paragraph_format.space_after = Pt(12)
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p_top.add_run("LAPORAN PROJECT KELOMPOK\nPEMODELAN DAN SIMULASI (KELAS E)")
    r.bold = True; r.font.size = Pt(15.5); r.font.color.rgb = NAVY

    doc.add_paragraph().paragraph_format.space_after = Pt(14)
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.35
    rt = p_title.add_run(
        "ANALISIS SIMULASI KEJADIAN DISKRIT:\n"
        "PERBANDINGAN SISTEM ANTREAN ZIPPYTEL vs. KLUNKYTEL (SOAL 10.2)\n"
        "DAN PENINGKATAN KAPASITAS SISTEM JOB-SHOP (SOAL 10.4)\n"
        "MENGGUNAKAN JAAMSIM DAN MICROSOFT EXCEL"
    )
    rt.bold = True; rt.font.size = Pt(13.5); rt.font.color.rgb = CHARCOAL

    p_ref = doc.add_paragraph()
    p_ref.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ref.paragraph_format.space_before = Pt(8)
    rr = p_ref.add_run("Acuan Buku: Averill M. Law, Simulation Modeling and Analysis (5th Ed., hlm. 603-604)")
    rr.italic = True; rr.font.size = Pt(11); rr.font.color.rgb = MUTED

    doc.add_paragraph().paragraph_format.space_after = Pt(28)

    p_by = doc.add_paragraph()
    p_by.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rby = p_by.add_run("Disusun Oleh Kelompok Kelas E:")
    rby.bold = True; rby.font.size = Pt(12)

    tbl_m = doc.add_table(rows=4, cols=3)
    tbl_m.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_m)
    m_rows = [
        ["No", "Nama Anggota", "NRP"],
        ["1", "Maleka Ghaniya", "5025241189"],
        ["2", "Denzel Daniels", "502524228"],
        ["3", "[Anggota Kelompok 3 — Isi Jika Ada]", "[NRP Anggota 3]"],
    ]
    for ri, rd in enumerate(m_rows):
        for ci, val in enumerate(rd):
            c = tbl_m.rows[ri].cells[ci]
            set_cell_shading(c, "1F4E78" if ri == 0 else ("F5F8FC" if ri % 2 == 1 else "FFFFFF"))
            set_cell_margins(c, top=60, bottom=60, left=110, right=110)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci != 1 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            ru = p.add_run(val)
            ru.font.name = "Times New Roman"; ru.font.size = Pt(11.5)
            if ri == 0:
                ru.bold = True; ru.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    doc.add_paragraph().paragraph_format.space_after = Pt(42)

    p_inst = doc.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.line_spacing = 1.3
    rinst = p_inst.add_run(
        "DEPARTEMEN TEKNIK INFORMATIKA\n"
        "FAKULTAS TEKNOLOGI ELEKTRO DAN INFORMATIKA CERDAS\n"
        "INSTITUT TEKNOLOGI SEPULUH NOPEMBER\n"
        "2026"
    )
    rinst.bold = True; rinst.font.size = Pt(12); rinst.font.color.rgb = NAVY

    # ------------------------------------------------------------------
    # BAGIAN AWAL (Nomor halaman Romawi: i, ii, iii, iv)
    # ------------------------------------------------------------------
    sec_front = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec_front)
    configure_page_numbering(sec_front, fmt="lowerRoman", start=1)

    # ABSTRAK (halaman i — spasi 1,15 standar abstrak agar pas 1 halaman)
    h_abs = doc.add_paragraph()
    h_abs.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h_abs.paragraph_format.space_after = Pt(10)
    ra = h_abs.add_run("ABSTRAK")
    ra.bold = True; ra.font.size = Pt(14); ra.font.color.rgb = NAVY
    for abs_txt, bp in [
        ("Pengambilan keputusan pada sistem stokastik kompleks seperti sistem antrean layanan dan fasilitas manufaktur job-shop tidak dapat mengandalkan satu kali pengamatan simulasi karena variabilitas acak dapat menyesatkan peringkat alternatif. Laporan ini menyajikan pemodelan, validasi, eksperimen multi-replikasi, serta analisis statistik formal terhadap dua studi kasus dari buku Averill M. Law (Simulation Modeling and Analysis, hlm. 603-604), yaitu Soal 10.2 (perbandingan sistem antrean Zippytel M/M/1 dan Klunkytel M/M/2) serta Soal 10.4 (peningkatan kapasitas mesin pada sistem job-shop lima stasiun kerja Section 2.7). Seluruh model discrete-event simulation dibangun dan dieksekusi menggunakan JaamSim 2026-05, sedangkan pengolahan statistik interval kepercayaan dan prosedur seleksi dua tahap dilakukan secara otomatis menggunakan formula aktif pada empat buku kerja Microsoft Excel terpisah.", None),
        ("Pada Soal 10.2, eksperimen Bagian (a) menggunakan 5 replikasi independen per sistem menghasilkan interval kepercayaan 90% Paired-t sebesar [-1,2717; 4,4207] menit, sedangkan Bagian (b) dengan 5 replikasi Zippytel dan 10 replikasi Klunkytel menghasilkan interval kepercayaan 90% Welch-t sebesar [-3,3465; 2,6142] menit (df = 9); kedua interval memuat nilai 0 sehingga belum menunjukkan signifikansi statistik pada ukuran sampel kecil. Penerapan Dudewicz-Dalal (DD) Procedure pada Bagian (c) (n0 = 20, P* = 0,90, d* = 0,40 menit, h1 = 1,896) membutuhkan N1 = 133 replikasi Zippytel dan N2 = 65 replikasi Klunkytel, menghasilkan weighted sample mean masing-masing 3,9732 menit dan 3,7411 menit. Klunkytel terpilih sebagai kandidat dengan rata-rata waktu tunggu terendah, dengan catatan interpretatif bahwa selisih 0,2321 menit masih berada di dalam indifference zone d* = 0,40 menit.", None),
        ("Pada Soal 10.4, validasi 20 replikasi model baseline [3, 2, 4, 3, 1] dengan warm-up 80 jam dan periode pengamatan 720 jam menghasilkan rata-rata overall average job total delay sebesar 12,4718 jam (S = 4,0706 jam) dengan utilisasi tertinggi pada WS2 (97,0%), WS4 (96,2%), dan WS1 (95,3%), selaras dengan beban kerja teoritis (99,0%, 97,3%, dan 96,0%). Prosedur DD pada tiga alternatif (n0 = 20, P* = 0,90, d* = 1,0 jam, h1 = 2,342) menghasilkan weighted sample mean sebesar 10,3555 jam untuk Alt A (+WS1, N1 = 186), 8,0321 jam untuk Alt B (+WS2, N2 = 23), dan 9,3348 jam untuk Alt C (+WS4, N3 = 110). Penambahan 1 mesin di WS2 terpilih tegas sebagai rekomendasi terbaik dengan keunggulan 1,30 jam (> d* = 1,0 jam) di atas WS4, membalikkan temuan tentatif satu replikasi pada Section 2.7.3 yang sebelumnya memenangkan WS4 tipis sebesar 0,1 jam.", None),
        ("Discrete-Event Simulation, JaamSim, Microsoft Excel, Paired-t, Welch-t, Dudewicz-Dalal Procedure, Sistem Antrean, Job-Shop.", "Kata Kunci: "),
    ]:
        pa_p = add_p(doc, abs_txt, bold_prefix=bp, space_after=6)
        pa_p.paragraph_format.line_spacing = 1.15
        for run in pa_p.runs:
            run.font.size = Pt(11.5)

    # KATA PENGANTAR (halaman ii)
    doc.add_page_break()
    h_kp = doc.add_paragraph()
    h_kp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rkp = h_kp.add_run("KATA PENGANTAR")
    rkp.bold = True; rkp.font.size = Pt(14); rkp.font.color.rgb = NAVY
    doc.add_paragraph()
    add_p(
        doc,
        "Puji syukur ke hadirat Tuhan Yang Maha Esa atas rahmat dan karunia-Nya sehingga laporan project kelompok mata kuliah Pemodelan dan Simulasi (Kelas E) ini dapat diselesaikan tepat waktu sesuai rencana implementasi yang telah ditetapkan. Laporan ini disusun untuk memenuhi tugas analisis simulasi kejadian diskrit dari buku referensi utama Averill M. Law, Simulation Modeling and Analysis, khususnya Soal 10.2 dan Soal 10.4."
    )
    add_p(
        doc,
        "Dalam penyusunan laporan ini, penulis berupaya menjaga prinsip keterlacakan data dan reproduktibilitas eksperimen secara ketat. Seluruh model dibangun dan dijalankan langsung melalui perangkat lunak JaamSim 2026-05, seluruh keluaran mentah replikasi disimpan dalam berkas .dat dan .rep terpisah yang bebas dari galat maupun nilai NaN, serta seluruh kalkulasi statistik dibangun menggunakan formula aktif di Microsoft Excel sehingga dapat diperiksa dan diverifikasi ulang oleh pembaca."
    )
    add_p(
        doc,
        "Penulis menyampaikan terima kasih kepada dosen pengampu mata kuliah Pemodelan dan Simulasi atas arahan dan materi yang diberikan, serta kepada seluruh anggota kelompok atas kerja sama dalam pemodelan, validasi silang, dan penyusunan dokumentasi. Penulis menyadari laporan ini masih memiliki ruang penyempurnaan, sehingga kritik dan saran yang membangun sangat diharapkan."
    )
    doc.add_paragraph()
    p_sig = doc.add_paragraph()
    p_sig.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig.add_run("Surabaya, Desember 2026\n\nTim Penyusun Kelompok Kelas E").font.size = Pt(12)

    # DAFTAR ISI (halaman iii)
    doc.add_page_break()
    h_toc = doc.add_paragraph()
    h_toc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rtoc = h_toc.add_run("DAFTAR ISI")
    rtoc.bold = True; rtoc.font.size = Pt(14); rtoc.font.color.rgb = NAVY
    p_toc = doc.add_paragraph()
    add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', font_size=11)

    # DAFTAR GAMBAR DAN DAFTAR TABEL (halaman iv)
    doc.add_page_break()
    h_lof = doc.add_paragraph()
    h_lof.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rlof = h_lof.add_run("DAFTAR GAMBAR")
    rlof.bold = True; rlof.font.size = Pt(14); rlof.font.color.rgb = NAVY
    p_lof = doc.add_paragraph()
    add_field(p_lof, 'TOC \\h \\z \\c "Gambar"', font_size=10.5)

    doc.add_paragraph()
    h_lot = doc.add_paragraph()
    h_lot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rlot = h_lot.add_run("DAFTAR TABEL")
    rlot.bold = True; rlot.font.size = Pt(14); rlot.font.color.rgb = NAVY
    p_lot = doc.add_paragraph()
    add_field(p_lot, 'TOC \\h \\z \\c "Tabel"', font_size=10.5)

    # ------------------------------------------------------------------
    # ISI UTAMA (BAB I - BAB VII: Nomor halaman Arab mulai dari 1!)
    # ------------------------------------------------------------------
    sec_main = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_margins(sec_main)
    configure_page_numbering(sec_main, fmt="decimal", start=1)

    # ==================================================================
    # BAB I — PENDAHULUAN (~2 halaman)
    # ==================================================================
    add_chapter(doc, "BAB I\nPENDAHULUAN", page_break=False)

    add_h2(doc, "1.1 Latar Belakang")
    add_p(
        doc,
        "Sistem layanan publik, jaringan telekomunikasi, maupun lantai produksi manufaktur pada umumnya beroperasi di bawah ketidakpastian tinggi yang bersumber dari fluktuasi kedatangan pelanggan, variasi waktu pelayanan, serta keterbatasan kapasitas sumber daya. Ketika kompleksitas rute pekerjaan dan ketergantungan antar-stasiun meningkat, pendekatan analitis tertutup dari teori antrean klasik sering kali tidak lagi mencukupi untuk memprediksi performa transien maupun kondisi tunak (steady-state) secara akurat. Dalam kondisi inilah Discrete-Event Simulation (DES) menjadi instrumen rekayasa yang sangat efektif untuk memodelkan dinamika sistem secara realistis sebelum keputusan investasi dilakukan di dunia nyata."
    )
    add_p(
        doc,
        "Meskipun simulasi menawarkan fleksibilitas tinggi, luaran dari suatu simulasi stokastik merupakan peubah acak yang bervariasi dari satu kali eksekusi (replikasi) ke replikasi lainnya. Sebagaimana ditekankan oleh Averill M. Law pada Example 10.1, pengambilan keputusan berdasarkan satu replikasi atau jumlah replikasi yang terlalu kecil mengandung risiko kesalahan seleksi yang besar: konfigurasi yang sejatinya inferior dapat tampak lebih unggul semata-mata karena kebetulan acak. Oleh karena itu, perbandingan sistem alternatif melalui simulasi harus disertai rancangan eksperimen yang baik serta metode inferensi statistik formal seperti interval kepercayaan (confidence interval) dan prosedur ranking-and-selection dua tahap."
    )
    add_p(
        doc,
        "Dalam tugas proyek kelompok ini, prinsip analisis output simulasi tersebut diterapkan secara komprehensif pada dua studi kasus klasik dari buku Averill M. Law (Simulation Modeling and Analysis, hlm. 603-604), yaitu Soal 10.2 mengenai perbandingan dua arsitektur server (Zippytel M/M/1 vs. Klunkytel M/M/2) dan Soal 10.4 mengenai keputusan penambahan satu unit mesin pada sistem job-shop lima stasiun kerja. Pemodelan dilakukan di JaamSim 2026-05 dan seluruh analisis statistik dibangun secara transparan di Microsoft Excel."
    )

    add_h2(doc, "1.2 Rumusan Masalah Soal 10.2")
    add_p(
        doc,
        "Berdasarkan spesifikasi Example 10.1 dan Soal 10.2 pada halaman 603 buku Law, rumusan masalah untuk studi kasus pertama meliputi: (1) bagaimana membangun dan memvalidasi model antrean Zippytel (M/M/1) dan Klunkytel (M/M/2) di JaamSim pada kondisi awal kosong dan menganggur untuk mengukur rata-rata delay 100 pelanggan pertama; (2) bagaimana menyusun dan menafsirkan interval kepercayaan 90% hampiran bagi selisih ekspektasi zeta = d_Z(100) - d_K(100) menggunakan pendekatan paired-t dengan n1 = n2 = 5 replikasi independen serta pendekatan Welch-t dengan n1 = 5 dan n2 = 10 replikasi independen; serta (3) sistem mana yang dipilih sebagai alternatif terbaik oleh Dudewicz-Dalal (DD) Procedure pada parameter n0 = 20, P* = 0,90, dan d* = 0,4 menit."
    )

    add_h2(doc, "1.3 Rumusan Masalah Soal 10.4")
    add_p(
        doc,
        "Berdasarkan model job-shop Section 2.7 dan Soal 10.4 pada halaman 604 buku Law, rumusan masalah untuk studi kasus kedua meliputi: (1) bagaimana memodelkan lima stasiun kerja berantrean FIFO dengan tiga tipe job berdistribusi layanan 2-Erlang serta memvalidasi konfigurasi baseline [3, 2, 4, 3, 1] pada kondisi steady-state (warm-up 80 jam dan pengamatan 720 jam); (2) workstation mana di antara WS1, WS2, dan WS4 yang direkomendasikan untuk menerima satu mesin tambahan berdasarkan Prosedur DD (n0 = 20, P* = 0,90, d* = 1 jam) dengan ukuran performa overall average job total delay; serta (3) bagaimana perbandingan rekomendasi DD terhadap hasil satu replikasi pada akhir Section 2.7.3 dan bagaimana keseluruhan studi dapat ditingkatkan berdasarkan moral Example 10.1."
    )

    add_h2(doc, "1.4 Tujuan Pengerjaan")
    add_p(doc, "Tujuan dari pelaksanaan proyek simulasi ini adalah sebagai berikut:")
    add_bullet(doc, "Membangun, memvalidasi, dan mendokumentasikan model simulasi kejadian diskrit untuk Soal 10.2 dan Soal 10.4 di JaamSim 2026-05 dengan output numerik yang terverifikasi bebas dari nilai NaN.", "Pemodelan dan Validasi: ")
    add_bullet(doc, "Melaksanakan eksperimen replikasi independen secara terkendali dan menyimpan seluruh data mentah (.dat dan .rep) secara terpisah untuk setiap bagian eksperimen.", "Pengendalian Data Replikasi: ")
    add_bullet(doc, "Menghitung interval kepercayaan 90% Paired-t dan Welch-t serta menjalankan Prosedur Dudewicz-Dalal dua tahap secara reproduktif melalui formula aktif di Microsoft Excel.", "Analisis Statistik Formal: ")
    add_bullet(doc, "Menyusun rekomendasi teknis yang objektif dan kritis bagi kedua studi kasus lengkap dengan evaluasi keterbatasan dan saran peningkatan studi.", "Perumusan Rekomendasi: ")

    add_h2(doc, "1.5 Batasan dan Asumsi")
    add_p(
        doc,
        "Agar model tetap setia pada spesifikasi buku Law dan hasil analisis dapat direproduksi secara eksak, ditetapkan beberapa batasan dan asumsi: (1) seluruh parameter distribusi kedatangan, waktu pelayanan, kapasitas mesin, dan probabilitas tipe job diambil persis dari Example 10.1 dan Section 2.7 tanpa modifikasi; (2) kapasitas antrean pada seluruh sistem dianggap tidak terbatas (infinite buffer) dan mengikuti disiplin First-In First-Out (FIFO) tanpa pembatalan (balking/reneging); (3) waktu perpindahan fisik job antar-workstation dan waktu penyiapan (setup) mesin diasumsikan nol; (4) seluruh replikasi antar-sistem dan antar-tahap dijalankan secara independen tanpa Common Random Numbers (CRN) agar asumsi independensi Welch-t dan Prosedur DD terpenuhi secara ketat; serta (5) biaya investasi mesin, kerusakan mesin, dan penjadwalan shift operator berada di luar cakupan model inti dan dibahas pada bagian saran pengembangan."
    )

    # ==================================================================
    # BAB II — LANDASAN TEORI (~3 halaman)
    # ==================================================================
    add_chapter(doc, "BAB II\nLANDASAN TEORI", page_break=True)

    add_h2(doc, "2.1 Discrete-Event Simulation")
    add_p(
        doc,
        "Discrete-Event Simulation (DES) adalah metode pemodelan sistem dinamis yang merepresentasikan perubahan keadaan sistem (state variables) hanya pada titik-titik waktu diskrit tertentu ketika suatu kejadian (event) berlangsung, seperti kedatangan entitas, dimulainya pelayanan, atau selesainya proses pada suatu sumber daya (Law, 2015). Berbeda dari simulasi kontinu yang menyelesaikan persamaan diferensial pada setiap langkah waktu kecil, mesin simulasi kejadian diskrit menggunakan mekanisme next-event time advance: jam simulasi meloncat langsung dari satu kejadian terjadwal pada Future Event List (FEL) ke kejadian berikutnya yang paling awal. Pendekatan ini membuat eksekusi ratusan replikasi berdurasi ratusan jam simulasi dapat diselesaikan hanya dalam hitungan detik tanpa kehilangan ketelitian kronologis."
    )
    add_p(
        doc,
        "Secara struktural, model DES tersusun atas entitas (objek yang mengalir melalui sistem seperti pelanggan atau job), atribut (properti lokal milik entitas seperti tipe job dan akumulasi waktu tunggu), sumber daya (server atau mesin berkapasitas terbatas), antrean (penampung entitas yang menunggu sumber daya), serta akumulator statistik yang merekam ukuran performa selama periode pengamatan. Berdasarkan sifat terminasinya, simulasi dibedakan menjadi simulasi terminating—yang memiliki kondisi berhenti alami seperti 100 pelanggan pertama pada Soal 10.2—dan simulasi non-terminating atau steady-state—yang meneliti perilaku jangka panjang sistem seperti model job-shop pada Soal 10.4."
    )

    add_h2(doc, "2.2 Sistem Antrean M/M/1 dan M/M/2")
    add_p(
        doc,
        "Dalam notasi Kendall, sistem antrean M/M/s menggambarkan proses kedatangan Markovian (antar-kedatangan eksponensial dengan laju lambda), waktu pelayanan Markovian (eksponensial dengan laju mu per server), serta s buah server identik yang dilayani satu antrean tunggal berdisiplin FIFO. Stabilitas jangka panjang mensyaratkan intensitas trafik (utilisasi) rho = lambda / (s * mu) < 1. Pada Example 10.1, Zippytel (M/M/1 dengan lambda = 1/menit, mu = 1/0,9 per menit) dan Klunkytel (M/M/2 dengan lambda = 1/menit, mu = 1/1,8 per menit per server) sengaja dirancang memiliki utilisasi identik rho = 0,90."
    )
    add_p(
        doc,
        "Secara analitis pada kondisi tunak (steady-state), waktu tunggu rata-rata dalam antrean M/M/1 diberikan oleh W_q = rho / (mu * (1 - rho)) = 8,10 menit, sedangkan untuk M/M/2 nilai steady-state W_q sedikit lebih kecil sekitar 7,67 menit karena efek penggabungan kapasitas (pooling) dan probabilitas tunggu Erlang-C yang lebih rendah. Akan tetapi, Soal 10.2 meneliti ukuran performa transien untuk 100 pelanggan pertama mulai dari kondisi kosong dan idle, di mana antrean belum sempat mencapai nilai steady-state penuh sehingga ekspektasi waktunya lebih rendah (d_Z(100) = 4,13 menit dan d_K(100) = 3,70 menit) dan harus diestimasi secara numerik melalui simulasi."
    )

    add_h2(doc, "2.3 Distribusi Eksponensial dan Erlang-2/Gamma")
    add_p(
        doc,
        "Distribusi eksponensial dengan rata-rata beta memiliki fungsi kepadatan probabilitas f(x) = (1/beta) * exp(-x/beta) untuk x >= 0, dengan variansi beta^2 dan koefisien variasi (CV) tepat sama dengan 1. Sifat khasnya adalah sifat tanpa ingatan (memoryless property), yang menjadikannya standar bagi waktu antar-kedatangan proses Poisson. Namun, untuk waktu pengerjaan operasi manufaktur di stasiun kerja, distribusi eksponensial sering terlalu bervariasi karena memunculkan probabilitas tertinggi pada durasi mendekati nol."
    )
    add_p(
        doc,
        "Oleh sebab itu, model job-shop Law Section 2.7 menggunakan distribusi 2-Erlang (khusus dari distribusi Gamma dengan parameter bentuk shape m = 2 dan skala scale = beta / 2). Distribusi 2-Erlang ekuivalen dengan penjumlahan dua peubah acak eksponensial independen bermasing-masing mean beta/2, sehingga memiliki rata-rata beta, variansi beta^2 / 2, dan koefisien variasi CV = 1 / sqrt(2) = 0,707 yang jauh lebih realistis bagi durasi pemesinan. Di JaamSim, distribusi 2-Erlang diimplementasikan secara eksak melalui objek GammaDistribution dengan menetapkan Shape = 2 dan Mean = beta."
    )

    add_h2(doc, "2.4 Replikasi dan Confidence Interval")
    add_p(
        doc,
        "Satu replikasi simulasi hanya menghasilkan satu realisasi observasi X_j dari suatu ukuran performa ber-ekspektasi mu. Untuk mengkuantifikasi ketidakpastian estimasi, dijalankan n replikasi independen dan identik (i.i.d.) X_1, X_2, ..., X_n dengan aliran bilangan acak yang saling bebas. Rata-rata sampel X_bar(n) dan variansi sampel tak bias S^2(n) dihitung sebagai dasar penyusunan interval kepercayaan (1 - alpha) x 100% berbasis distribusi t-Student dengan derajat kebebasan n - 1:"
    )
    add_formula(doc, "X_bar(n) = (1/n) sum(X_j),    S^2(n) = [1/(n-1)] sum(X_j - X_bar(n))^2", "2.1")
    add_formula(doc, "CI_(1-alpha) = X_bar(n) +/- t_(n-1; 1 - alpha/2) * sqrt(S^2(n) / n)", "2.2")
    add_p(
        doc,
        "Besaran half-width (HW) berbanding terbalik dengan akar jumlah replikasi sqrt(n). Artinya, untuk mempersempit lebar interval kepercayaan menjadi separuhnya dibutuhkan empat kali lipat jumlah replikasi. Apabila selisih dua sistem dibandingkan menggunakan interval kepercayaan, keberadaan nilai 0 di dalam interval menunjukkan bahwa pada tingkat kepercayaan (1 - alpha) x 100%, bukti statistik belum cukup kuat untuk menyatakan kedua sistem berbeda secara signifikan."
    )

    add_h2(doc, "2.5 Paired-t dan Welch-t")
    add_p(
        doc,
        "Ketika membandingkan ekspektasi dua sistem zeta = mu_1 - mu_2 menggunakan jumlah replikasi yang sama (n1 = n2 = n), pendekatan paired-t membentuk variabel selisih Z_j = X_1j - X_2j untuk setiap pasangan j = 1, ..., n. Pendekatan ini tidak mensyaratkan kesamaan variansi kedua sistem maupun independensi antara X_1j dan X_2j, sehingga berlaku baik ketika Common Random Numbers (CRN) dipakai maupun ketika kedua sistem disimulasikan secara independen (seperti diminta pada Soal 10.2a). Namun apabila tidak menggunakan CRN, pasangan berdasarkan indeks replikasi memiliki derajat kebebasan lebih kecil (n - 1) tanpa manfaat korelasi positif."
    )
    add_p(
        doc,
        "Apabila jumlah replikasi kedua sistem berbeda (n1 != n2) dan variansi populasi tidak diasumsikan sama, digunakan pendekatan Welch-t (modified two-sample-t) dengan syarat kedua sampel saling independen (Welch, 1938; Law, 2015). Estimasi derajat kebebasan Welch-Satterthwaite f_hat dihitung dari rasio variansi rata-rata kedua sampel:"
    )
    add_formula(doc, "f_hat = (S1^2/n1 + S2^2/n2)^2 / [ (S1^2/n1)^2/(n1-1) + (S2^2/n2)^2/(n2-1) ]", "2.3")
    add_formula(doc, "CI_(1-alpha)(zeta) = (X_bar_1 - X_bar_2) +/- t_(round(f_hat); 1-alpha/2) * sqrt(S1^2/n1 + S2^2/n2)", "2.4")

    add_h2(doc, "2.6 Dudewicz-Dalal Procedure")
    add_p(
        doc,
        "Dalam permasalahan memilih satu sistem terbaik di antara k >= 2 alternatif dengan variansi tidak diketahui dan tidak diasumsikan sama, Dudewicz dan Dalal (1975) merumuskan prosedur seleksi dua tahap (DD Procedure) berbasis pendekatan indifference-zone. Peneliti menetapkan probabilitas seleksi benar minimal P* (dalam rentang 1/k < P* < 1) serta batas perbedaan praktis bermakna d* > 0 (indifference-zone amount). Jika selisih ekspektasi sejati antara sistem terbaik dan sistem terbaik kedua sedikitnya sebesar d*, prosedur menjamin probabilitas memilih sistem terbaik minimal sebesar P*."
    )
    add_p(
        doc,
        "Pada Tahap 1, dijalankan n0 >= 2 replikasi independen awal (pilot runs) untuk setiap sistem i = 1, ..., k guna memperoleh rata-rata tahap pertama X_bar_i^(1)(n0) dan variansi sampel S_i^2(n0). Dengan konstanta kritis h1 yang bergantung pada (k, P*, n0) dari Tabel 10.4 / Tabel 10.11 Appendix 10B buku Law, jumlah total replikasi N_i untuk masing-masing sistem ditentukan oleh:"
    )
    add_formula(doc, "N_i = max{ n0 + 1,  ceil( h1^2 * S_i^2(n0) / (d*)^2 ) }", "2.5")
    add_p(
        doc,
        "Pada Tahap 2, dijalankan N_i - n0 replikasi tambahan independen bagi setiap sistem untuk memperoleh rata-rata tahap kedua X_bar_i^(2)(N_i - n0). Bobot tahap pertama W_i1 dan bobot tahap kedua W_i2 serta rata-rata tertimbang (weighted sample mean) X_tilde_i(N_i) kemudian dihitung sebagai berikut:"
    )
    add_formula(doc, "W_i1 = (n0 / N_i) * [ 1 + sqrt( 1 - (N_i / n0) * (1 - ((N_i - n0) * (d*)^2) / (h1^2 * S_i^2(n0))) ) ]", "2.6")
    add_formula(doc, "W_i2 = 1 - W_i1,      X_tilde_i(N_i) = W_i1 * X_bar_i^(1)(n0) + W_i2 * X_bar_i^(2)(N_i - n0)", "2.7")
    add_p(
        doc,
        "Untuk masalah minimisasi (seperti waktu tunggu antrean), sistem dengan nilai X_tilde_i(N_i) terkecil dipilih sebagai sistem terbaik. Apabila selisih nilai teramati antar-kandidat lebih kecil dari d*, kedua sistem secara praktis dianggap berada di dalam zona indiferensi sehingga klaim keunggulan statistik harus dinyatakan secara proporsional dan hati-hati."
    )

    add_h2(doc, "2.7 Warm-up, Steady-State, Utilization, dan Job-Shop")
    add_p(
        doc,
        "Sistem job-shop merupakan fasilitas manufaktur fleksibel yang terdiri atas beberapa stasiun kerja (workstation) berkapasitas mesin paralel, di mana setiap jenis produk (job type) menempuh urutan stasiun (routing) dan waktu pemrosesan yang berbeda. Karena aliran antar-stasiun saling memengaruhi melalui antrean bersama, penumpukan pada satu stasiun berutilisasi sangat tinggi (bottleneck) akan mendominasi total waktu tunggu job di seluruh pabrik."
    )
    add_p(
        doc,
        "Untuk mengevaluasi performa jangka panjang (steady-state) job-shop, simulasi yang dimulai dari lantai produksi kosong mengalami fase transien awal dengan waktu tunggu yang secara artifisial lebih rendah dari kondisi operasional normal. Metode replication/deletion mengatasi bias inisialisasi ini dengan membuang data selama periode warm-up sepanjang l (pada Soal 10.4 sebesar 10 hari kerja = 80 jam) dan hanya mengumpulkan statistik pada periode pengamatan berikutnya (90 hari kerja = 720 jam). Utilisasi rata-rata suatu stasiun kerja diukur sebagai rasio rata-rata mesin sibuk terhadap kapasitas total mesin (UnitsInUseAverage / Capacity), yang berfungsi sebagai indikator utama dalam memvalidasi kebenaran beban aliran dan mengidentifikasi bottleneck."
    )

    # ==================================================================
    # BAB III — METODOLOGI DAN TOOLS (~2 halaman)
    # ==================================================================
    add_chapter(doc, "BAB III\nMETODOLOGI DAN TOOLS", page_break=True)

    add_h2(doc, "3.1 Sumber Parameter dan Input Analysis yang Diperlukan")
    add_p(
        doc,
        "Input Analysis merupakan tahapan krusial dalam pemodelan simulasi untuk memetakan seluruh sumber keacakan (randomness) sistem nyata menjadi distribusi probabilitas masukan yang valid. Secara umum, pelaksanaan Input Analysis pada studi simulasi industri meliputi empat langkah metodologis: (1) pengumpulan data historis operasional (waktu antar-kedatangan order, proporsi jenis produk, dan catatan durasi pemesinan per operasi); (2) pengujian asumsi independensi dan stasioneritas data (misalnya melalui plot deret waktu dan autokorelasi); (3) pemilihan keluarga distribusi teoretis serta estimasi parameter (Maximum Likelihood Estimation / Method of Moments); serta (4) uji kecocokan distribusi (Goodness-of-Fit tests) menggunakan uji Chi-Square, Kolmogorov-Smirnov (K-S), atau Anderson-Darling beserta pemeriksaan visual Q-Q plot dan histogram."
    )
    add_p(
        doc,
        "Pada proyek ini, hasil spesifikasi distribusi masukan bersumber langsung dari benchmark buku teks Averill M. Law, Simulation Modeling and Analysis (Edisi ke-5): pada Soal 10.2 (Example 10.1, hlm. 603) dibutuhkan dua variabel input stokastik, yakni waktu antar-kedatangan berdistribusi Eksponensial (mean 1,0 menit, CV = 1, merepresentasikan proses kedatangan Poisson tanpa ingatan) dan waktu pelayanan Eksponensial (0,9 menit untuk Zippytel; 1,8 menit/server untuk Klunkytel). Sementara itu, pada Soal 10.4 (Section 2.7, hlm. 604) dibutuhkan tiga kelompok variabel input stokastik: (a) waktu antar-kedatangan job berdistribusi Eksponensial mean 0,25 jam (4 job/jam); (b) distribusi diskrit probabilitas bauran produk (product mix) untuk Type 1 (0,30), Type 2 (0,50), dan Type 3 (0,20); serta (c) 12 distribusi waktu pemrosesan mesin berdistribusi 2-Erlang (Gamma dengan Shape = 2, CV = 0,707) yang dipilih karena durasi pemesinan manufaktur memiliki variabilitas lebih rendah dibanding distribusi eksponensial dan tidak memusat di dekat nol. Konstanta kritis Prosedur DD diambil dari Table 10.4 / Table 10.11 Appendix 10B (h1 = 1,896 untuk k = 2 dan h1 = 2,342 untuk k = 3 pada P* = 0,90 dan n0 = 20)."
    )
    add_styled_table(
        doc,
        "Ringkasan Input Analysis: identifikasi variabel acak, distribusi, parameter, dan implementasi di JaamSim.",
        ["Studi Kasus", "Variabel Masukan Stokastik", "Distribusi & Parameter", "Objek JaamSim"],
        [
            ["Soal 10.2", "Waktu antar-kedatangan pelanggan", "Eksponensial (mean 1,0 menit)", "ExponentialDistribution"],
            ["Soal 10.2", "Waktu pelayanan Zippytel / Klunkytel", "Eksponensial (0,9 mnt / 1,8 mnt)", "ExponentialDistribution"],
            ["Soal 10.4", "Waktu antar-kedatangan job pabrik", "Eksponensial (mean 0,25 jam)", "ExponentialDistribution"],
            ["Soal 10.4", "Bauran tipe produk (Job Type 1, 2, 3)", "Diskrit (0,30; 0,50; 0,20)", "DiscreteDistribution"],
            ["Soal 10.4", "Waktu proses 12 operasi di WS1-WS5", "2-Erlang / Gamma (Shape = 2)", "GammaDistribution"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER],
        font_size=9.0,
    )

    add_h2(doc, "3.2 JaamSim sebagai Alat Pemodelan dan Simulasi")
    add_p(
        doc,
        "JaamSim 2026-05 dipilih sebagai perangkat lunak utama pemodelan dan eksekusi Discrete-Event Simulation. JaamSim merupakan simulator sumber terbuka berbasis Java yang menyediakan pustaka objek Process Flow lengkap (EntityGenerator, Queue, Server, Resource, Seize, EntityDelay, Release, Assign, Branch, Statistics, EntitySink) serta distribusi probabilitas eksak (ExponentialDistribution, DiscreteDistribution, GammaDistribution). Keunggulan utama JaamSim untuk penelitian ini meliputi: (1) seluruh konfigurasi model tersimpan dalam berkas teks terstruktur (.cfg) yang mudah diaudit, direplikasi, dan dikendalikan versinya; (2) dukungan bawaan terhadap Multiple Runs dengan pengaturan GlobalSubstreamSeed eksplisit dan InitializationDuration untuk periode warm-up; serta (3) kemampuan eksekusi mode headless (-h) yang menghasilkan berkas keluaran mentah per replikasi (.dat) dan laporan validasi terperinci (.rep) secara otomatis dan cepat."
    )

    add_h2(doc, "3.3 Microsoft Excel sebagai Alat Analisis Statistik")
    add_p(
        doc,
        "Microsoft Excel (Office 16.0) digunakan secara khusus untuk pengolahan data statistik pasca-simulasi. Sesuai Struktur Folder Bagian 21 Implementation Plan, analisis dipisahkan ke dalam empat workbook khusus: Analysis_Paired_t.xlsx, Analysis_Welch_t.xlsx, dan Analysis_DD_10_2.xlsx untuk Soal 10.2, serta Analysis_DD_10_4.xlsx untuk Soal 10.4. Seluruh perhitungan menggunakan formula Excel aktif—meliputi AVERAGE, VAR.S, STDEV.S, COUNT, ROUND, ROUNDUP, MAX, MIN, SQRT, T.INV.2T, IF, dan INDEX/MATCH—sehingga setiap hasil interval kepercayaan, derajat kebebasan Welch, kebutuhan total replikasi N_i, bobot DD, dan rata-rata tertimbang X_tilde dihitung langsung dari kolom data mentah replikasi JaamSim tanpa angka tempelan."
    )

    add_h2(doc, "3.4 Alur Umum Penelitian")
    add_p(
        doc,
        "Pelaksanaan proyek mengikuti alur sistematis enam tahap yang diterapkan terpisah untuk Soal 10.2 dan Soal 10.4: (1) identifikasi parameter buku Law dan perancangan arsitektur model; (2) pembangunan berkas model .cfg di JaamSim; (3) uji validasi satu replikasi (.rep) untuk menjamin logika aliran, jumlah entitas, dan ketiadaan nilai NaN; (4) eksekusi eksperimen replikasi independen (Paired-t, Welch-t, Pilot Tahap 1 DD, dan Tambahan Tahap 2 DD) dengan penyimpanan berkas .dat terpisah di direktori OUTPUT; (5) impor data mentah ke empat workbook Excel berformula aktif disertai verifikasi silang 0 galat formula; serta (6) penyusunan grafik, interpretasi statistik kritis, perbandingan terhadap referensi buku Law, dan penulisan laporan."
    )
    add_styled_table(
        doc,
        "Struktur organisasi folder proyek dan pembagian peran tim (Implementation Plan Bagian 21-22).",
        ["Direktori / Peran", "Cakupan Berkas Utama", "Tanggung Jawab"],
        [
            ["SOAL_10_2/ (Anggota 1)", "MODEL/*.cfg, OUTPUT/Part_A..C/*.dat, EXCEL/*.xlsx", "Pemodelan, validasi, dan eksekusi Zippytel & Klunkytel di JaamSim."],
            ["SOAL_10_4/ (Anggota 2)", "MODEL/Baseline & AltA..C.cfg, OUTPUT/*/*.dat, Analysis_DD_10_4.xlsx", "Pemodelan baseline job-shop, validasi utilisasi, dan eksperimen 3 alternatif."],
            ["FINAL_REPORT/ (Anggota 3)", "Combined_Report.docx, Combined_Report.pdf, figures/*.png", "Audit formula Excel, visualisasi grafik, integrasi dan QC laporan gabungan."],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=9.2,
    )

    add_h2(doc, "3.5 Prosedur Validasi dan Pengendalian Data")
    add_p(
        doc,
        "Untuk memenuhi kriteria quality control (Bagian 23 dan 26 Implementation Plan), diterapkan empat lapis pengendalian mutu: (1) pemeriksaan unit dan ekspresi output JaamSim dengan menempatkan blok RunOutputList di akhir berkas .cfg sehingga seluruh UnitType (TimeUnit) telah terdefinisi sebelum evaluasi; (2) verifikasi programatis terhadap seluruh berkas .dat guna memastikan 0 nilai NaN atau tak hingga, tepat 100 pelanggan terproses pada Soal 10.2, dan tepat 720 jam periode statistik setelah 80 jam warm-up pada Soal 10.4; (3) pengendalian seed menggunakan kombinasi RandomSeed dan offset GlobalSubstreamSeed yang saling lepas antar-eksperimen dan antar-tahap; serta (4) audit otomatis terhadap seluruh keempat berkas Excel melalui Microsoft Excel COM (CalculateFullRebuild) yang mengonfirmasi 0 galat formula (#REF!, #NAME?, #VALUE!, #NUM!, #DIV/0!) dan selisih numerik maksimum di bawah 10^-14 terhadap perhitungan rujukan."
    )

    # ==================================================================
    # BAB IV — IMPLEMENTASI DAN ANALISIS SOAL 10.2 (~5-6 halaman)
    # ==================================================================
    write_chapter_4_soal_10_2(doc, data, chapter_prefix="4", add_top_heading=True)

    # ==================================================================
    # BAB V — IMPLEMENTASI DAN ANALISIS SOAL 10.4 (~6-7 halaman)
    # ==================================================================
    write_chapter_5_soal_10_4(doc, data, chapter_prefix="5", add_top_heading=True)

    # ==================================================================
    # BAB VI — PEMBAHASAN HASIL (~2-3 halaman)
    # ==================================================================
    add_chapter(doc, "BAB VI\nPEMBAHASAN HASIL", page_break=True)

    add_h2(doc, "6.1 Perbandingan dan Interpretasi Hasil Soal 10.2")
    add_p(
        doc,
        "Sintesis ketiga eksperimen pada Soal 10.2 memperlihatkan evolusi ketajaman inferensi statistik seiring meningkatnya jumlah replikasi. Pada Bagian (a) dengan n1 = n2 = 5 replikasi independen, interval kepercayaan 90% Paired-t sebesar [-1,2717; 4,4207] menit memiliki lebar total 5,69 menit dan mencakup nilai 0. Pada Bagian (b) dengan n1 = 5 dan n2 = 10, interval Welch-t sebesar [-3,3465; 2,6142] menit bahkan sedikit lebih lebar (5,96 menit) dan membalikkan tanda estimasi titik menjadi negatif (-0,3662 menit) karena kemunculan dua replikasi Klunkytel berdelay tinggi. Kedua hasil tersebut membuktikan secara empiris bahwa pada sistem antrean berutilisasi rho = 0,90, ukuran sampel 5 hingga 10 replikasi tidak memiliki daya uji memadai untuk mendeteksi selisih ekspektasi sejati yang relatif kecil (zeta = 0,43 menit)."
    )
    add_p(
        doc,
        "Ketika Prosedur Dudewicz-Dalal diterapkan pada Bagian (c), mekanisme dua tahap secara adaptif mengalokasikan replikasi tambahan lebih besar kepada sistem yang variansi pilotnya lebih tinggi (N1 = 133 untuk Zippytel dengan S1^2 = 5,89; N2 = 65 untuk Klunkytel dengan S2^2 = 2,87). Hasil weighted sample mean langsung mendekati nilai teoritis Law secara impresif: Zippytel 3,9732 menit (selisih 0,16 menit dari 4,13) dan Klunkytel 3,7411 menit (selisih hanya 0,04 menit dari 3,70). Namun secara metodologis penting ditekankan bahwa selisih teramati 0,2321 menit masih lebih kecil dari d* = 0,40 menit; oleh karena itu, meskipun Klunkytel terpilih dan konsisten dengan teori, kedua sistem secara praktis masih tergolong berdekatan di dalam zona indiferensi pada toleransi 0,40 menit."
    )

    add_h2(doc, "6.2 Perbandingan dan Interpretasi Hasil Soal 10.4")
    add_p(
        doc,
        "Pada Soal 10.4, mekanisme adaptif Prosedur DD terlihat jauh lebih kontras dibandingkan Soal 10.2. Penambahan satu mesin pada WS1 (Alt A) dan WS4 (Alt C) tetap meninggalkan WS2 pada tingkat utilisasi kritis sekitar 97% (teoritis 99,0%), sehingga antrean panjang dan variansi delay ekstrem terus terjadi (S1^2 = 33,80 dan S3^2 = 20,01) dan memaksa Prosedur DD menjalankan 186 serta 110 replikasi. Sebaliknya, penambahan satu mesin pada WS2 (Alt B) langsung melonggarkan bottleneck paling jenuh dari 99% menjadi sekitar 66%, sehingga tidak hanya menekan rata-rata total delay menjadi 8,0321 jam (turun 35,6% dari baseline 12,4718 jam), tetapi juga memangkas variansi delay hingga kurang dari seperempatnya (S2^2 = 4,02) sehingga cukup membutuhkan 23 replikasi."
    )
    add_p(
        doc,
        "Perbedaan antara rekomendasi DD (Alt B +WS2, 8,03 jam vs. Alt C +WS4, 9,33 jam) dengan temuan satu replikasi pada akhir Section 2.7.3 (WS4 7,5 jam vs. WS2 7,6 jam) merupakan ilustrasi nyata dari moral Example 10.1. Selisih 0,1 jam pada satu replikasi sepenuhnya tenggelam oleh standar deviasi replikasi job-shop sebesar 4 hingga 6 jam. Dengan demikian, keputusan kapasitas produksi yang bernilai investasi tinggi wajib bertumpu pada prosedur seleksi multi-replikasi yang mengontrol probabilitas kesalahan seleksi."
    )

    add_h2(doc, "6.3 Rekomendasi Decision Policy dan Alternatif Kebijakan")
    add_p(
        doc,
        "Berdasarkan seluruh analisis output simulasi pada BAB IV dan BAB V, dapat dirumuskan rekomendasi Decision Policy (kebijakan pengambilan keputusan operasional dan investasi kapasitas) yang lebih baik dibandingkan pendekatan heuristik satu replikasi, lengkap dengan evaluasi alternatif kebijakan yang tersedia bagi manajemen."
    )
    add_p(
        doc,
        "Untuk Soal 10.2 (Kebijakan Arsitektur Server Layanan), kebijakan memilih arsitektur multi-server paralel dengan satu antrean bersama (Klunkytel, M/M/2) direkomendasikan dibandingkan satu server cepat (Zippytel, M/M/1) apabila tujuan utama adalah menekan waktu tunggu antrean pada kapasitas total terpasang yang sama (X_tilde 3,7411 menit vs. 3,9732 menit) serta menjaga toleransi kegagalan (jika satu server terganggu, server kedua masih dapat melayani antrean). Namun, karena selisih 0,2321 menit berada di dalam indifference zone d* = 0,40 menit, alternatif kebijakan yang lebih baik untuk keputusan akhir di lapangan adalah menggabungkan hasil simulasi ini dengan kriteria biaya akuisisi dan pemeliharaan: jika harga dua unit server Klunkytel jauh lebih mahal dibanding satu unit server cepat Zippytel, manajemen dapat memilih Zippytel karena perbedaan waktu tunggu antreannya tidak melampaui ambang praktis 0,40 menit."
    )
    add_p(
        doc,
        "Untuk Soal 10.4 (Kebijakan Peningkatan Kapasitas dan Operasional Pabrik Job-Shop), rekomendasi Decision Policy utama adalah menerapkan Kebijakan Ekspansi Kapasitas Berbasis Bottleneck dan Seleksi Statistik DD, yaitu memprioritaskan penambahan 1 mesin pada Workstation 2 ([3, 3, 4, 3, 1]). Kebijakan ini unggul jauh dibandingkan kebijakan berbasis satu replikasi Section 2.7.3 (+WS4) maupun kebijakan berbasis frekuensi kunjungan (+WS1), karena secara simultan menurunkan delay total sebesar 35,6% (dari 12,4718 menjadi 8,0321 jam) dan memangkas variansi delay hingga 75,8% (dari 16,57 menjadi 4,02). Apabila anggaran investasi di masa depan memungkinkan ekspansi bertahap (multi-stage capacity policy), urutan penambahan mesin yang paling rasional secara berurutan adalah: Tahap 1 menambah 1 mesin di WS2 (menurunkan rho_2 dari 99,0% ke 66,0%), Tahap 2 menambah 1 mesin di WS4 (menurunkan rho_4 dari 97,3% ke 73,0%), dan Tahap 3 menambah 1 mesin di WS1 (menurunkan rho_1 dari 96,0% ke 72,0%). Di luar kebijakan penambahan mesin, alternatif kebijakan operasional tanpa biaya modal (zero-capex policy) yang layak diuji adalah penggantian aturan antrean FIFO menjadi Shortest Processing Time (SPT) atau Earliest Due Date (EDD) pada stasiun padat serta pengendalian laju pelepasan order (CONWIP) untuk membatasi WIP."
    )
    add_styled_table(
        doc,
        "Matriks perbandingan alternatif Decision Policy untuk Soal 10.2 dan Soal 10.4.",
        ["Kasus", "Alternatif Decision Policy", "Dampak Utama / Estimasi Performa", "Rekomendasi"],
        [
            ["Soal 10.2", "Policy 1: 1 Server Cepat (Zippytel M/M/1)", "Delay 3,9732 mnt; risiko single point of failure.", "Alternatif jika biaya jauh lebih murah"],
            ["Soal 10.2", "Policy 2: 2 Server Paralel FIFO (Klunkytel M/M/2)", "Delay terendah 3,7411 mnt; variansi pilot lebih kecil.", "Direkomendasikan (selisih < d* = 0,4 mnt)"],
            ["Soal 10.4", "Policy A: Tambah 1 Mesin WS1 [4,2,4,3,1]", "Delay 10,3555 jam (-17,0%); WS2 tetap jenuh (S^2=33,8).", "Tidak direkomendasikan sebagai prioritas 1"],
            ["Soal 10.4", "Policy B: Tambah 1 Mesin WS2 [3,3,4,3,1]", "Delay terendah 8,0321 jam (-35,6%); stabil (S^2=4,02).", "DIREKOMENDASIKAN UTAMA (Unggul > d*)"],
            ["Soal 10.4", "Policy C: Tambah 1 Mesin WS4 [3,2,4,4,1]", "Delay 9,3348 jam (-25,2%); terbaik versi 1 rep buku.", "Prioritas tahap 2 jika ada anggaran lanjut"],
            ["Soal 10.4", "Policy D: Ekspansi Bertahap & Aturan SPT/CONWIP", "Menurunkan bottleneck berantai WS2 -> WS4 -> WS1.", "Alternatif jangka panjang & zero-capex"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        highlight_row=3,
        font_size=8.6,
    )

    add_h2(doc, "6.4 Evaluasi Penggunaan JaamSim dan Excel")
    add_p(
        doc,
        "Kombinasi JaamSim 2026-05 dan Microsoft Excel terbukti sangat efektif, transparan, dan saling melengkapi. JaamSim unggul dalam kejelasan struktur alur kejadian diskrit, akurasi distribusi probabilitas (eksponensial, diskrit, dan Gamma/2-Erlang), manajemen warm-up melalui InitializationDuration, serta kecepatan eksekusi headless yang menyelesaikan ratusan replikasi 800 jam hanya dalam sekitar 73 detik. Di sisi lain, Microsoft Excel menyediakan transparansi penuh bagi audit perhitungan statistik karena setiap sel formula (AVERAGE, VAR.S, T.INV.2T, ROUNDUP, SQRT, INDEX/MATCH) dapat diperiksa langsung dan diverifikasi tanpa galat. Pengalaman pada tahap validasi awal juga menegaskan pentingnya memeriksa status eksekusi sebelum mengambil tangkapan layar GUI agar tampilan tidak berhenti pada kondisi inisialisasi 0% (NaN), serta memverifikasi angka langsung pada berkas keluaran .dat dan .rep."
    )

    add_h2(doc, "6.5 Keterbatasan Model dan Eksperimen")
    add_p(
        doc,
        "Beberapa keterbatasan yang perlu dicatat dari studi ini antara lain: (1) pada Soal 10.4, ruang kandidat dibatasi hanya pada tiga stasiun kerja (WS1, WS2, dan WS4) mengikuti penyaringan awal satu replikasi Fig. 2.46, meskipun secara metodologis idealnya kelima stasiun diikutsertakan langsung; (2) pada konfigurasi baseline dan alternatif yang masih memiliki stasiun berutilisasi 97-99%, periode warm-up 80 jam (10 hari kerja) masih berpotensi menyisakan sedikit efek transien awal dibandingkan kondisi asimtotik jangka sangat panjang; (3) ketiadaan Common Random Numbers (CRN) pada Bagian 10.2(a) dan Prosedur DD klasik membuat jumlah replikasi yang diperlukan relatif besar pada sistem bervariansi tinggi; serta (4) model belum memodelkan kendala operasional nyata seperti kerusakan mesin (downtime), waktu setup antar-tipe job, kapasitas buffer terbatas, maupun perbedaan harga pembelian mesin antar-workstation."
    )

    # ==================================================================
    # BAB VII — KESIMPULAN DAN SARAN (~1-2 halaman)
    # ==================================================================
    add_chapter(doc, "BAB VII\nKESIMPULAN DAN SARAN", page_break=True)

    add_h2(doc, "7.1 Kesimpulan Soal 10.2")
    add_p(
        doc,
        "Berdasarkan pemodelan dan eksekusi simulasi di JaamSim 2026-05 serta analisis statistik di Microsoft Excel untuk perbandingan sistem Zippytel (M/M/1) dan Klunkytel (M/M/2) pada 100 pelanggan pertama, disimpulkan hal-hal berikut: (1) pendekatan Paired-t 90% CI dengan n1 = n2 = 5 replikasi independen (tanpa CRN) menghasilkan CI 90% = [-1,2717; 4,4207] menit yang memuat 0; (2) pendekatan Welch-t 90% CI dengan n1 = 5 dan n2 = 10 replikasi independen menghasilkan df = 9 dan CI 90% = [-3,3465; 2,6142] menit yang juga memuat 0, sehingga sampel kecil belum mampu membedakan kedua sistem secara signifikan; serta (3) Prosedur Dudewicz-Dalal (n0 = 20, P* = 0,90, d* = 0,40 menit, h1 = 1,896) memilih Klunkytel (N2 = 65, weighted mean 3,7411 menit) atas Zippytel (N1 = 133, weighted mean 3,9732 menit). Meskipun peringkat dan estimasinya sangat konsisten dengan acuan Law Example 10.1 (3,70 vs. 4,13 menit), selisih 0,2321 menit masih berada di dalam indifference zone d* = 0,40 menit sehingga keunggulan Klunkytel bersifat moderat."
    )

    add_h2(doc, "7.2 Kesimpulan Soal 10.4")
    add_p(
        doc,
        "Berdasarkan simulasi model job-shop lima stasiun kerja dengan periode warm-up 80 jam dan pengamatan 720 jam di JaamSim 2026-05, disimpulkan bahwa: (1) model baseline [3, 2, 4, 3, 1] tervalidasi dengan rata-rata overall average job total delay sebesar 12,4718 jam (20 replikasi) dan profil utilisasi yang cocok dengan beban kerja teoritis, menempatkan WS2 (97,0%; teoritis 99,0%) sebagai bottleneck terberat; (2) Prosedur Dudewicz-Dalal (k = 3, n0 = 20, P* = 0,90, d* = 1,0 jam, h1 = 2,342) secara meyakinkan merekomendasikan Alternatif B: penambahan 1 mesin pada Stasiun Kerja 2 ([3, 3, 4, 3, 1]) dengan weighted mean terendah 8,0321 jam (N2 = 23), turun 35,6% dari baseline dan unggul 1,30 jam (> d*) atas Alternatif C (+WS4, 9,3348 jam, N3 = 110) serta 2,32 jam atas Alternatif A (+WS1, 10,3555 jam, N1 = 186); dan (3) hasil ini membalikkan kesimpulan tentatif satu replikasi pada akhir Section 2.7.3 yang sebelumnya memilih WS4, sekaligus membuktikan pentingnya seleksi statistik multi-replikasi."
    )

    add_h2(doc, "7.3 Saran Pengembangan")
    add_p(doc, "Untuk penelitian atau penerapan praktis lanjutan, disarankan empat pengembangan utama:")
    add_bullet(doc, "Mengikutsertakan seluruh k = 5 stasiun kerja (WS1 hingga WS5) secara langsung dalam prosedur seleksi tanpa penyaringan kandidat dari satu replikasi awal, sesuai moral Example 10.1.", "Perluasan Ruang Kandidat: ")
    add_bullet(doc, "Mengevaluasi kombinasi penambahan lebih dari satu mesin (khususnya +1 mesin di WS2 dan +1 mesin di WS4 secara simultan) dengan mengintegrasikan analisis biaya investasi dan ROI.", "Optimasi Multi-Mesin dan Biaya: ")
    add_bullet(doc, "Menerapkan teknik reduksi variansi Common Random Numbers (CRN) bersama prosedur seleksi modern yang mendukung korelasi (seperti Nelson-Matejcik atau KN) serta melakukan uji sensitivitas terhadap nilai d* lebih kecil (misalnya 0,20 menit pada Soal 10.2 dan 0,50 jam pada Soal 10.4).", "Efisiensi Statistik dan Sensitivitas: ")
    add_bullet(doc, "Menambahkan dinamika operasional realistis seperti kegagalan mesin (MTBF/MTTR), waktu setup, keterbatasan ruang antrean, dan pengujian periode warm-up lebih panjang (misalnya metode Welch graphical procedure) untuk memastikan kondisi steady-state penuh.", "Pengayaan Realisme Model: ")

    # ------------------------------------------------------------------
    # BAGIAN AKHIR: DAFTAR PUSTAKA & LAMPIRAN (melanjutkan penomoran halaman Arab)
    # ------------------------------------------------------------------
    add_chapter(doc, "DAFTAR PUSTAKA", page_break=True)
    refs = [
        "Banks, J., Carson, J. S., Nelson, B. L., & Nicol, D. M. (2010). Discrete-Event System Simulation (5th ed.). Pearson Education.",
        "Dudewicz, E. J., & Dalal, S. R. (1975). Allocation of observations in ranking and selection with unequal variances. Sankhya: The Indian Journal of Statistics, Series B, 37(1), 28-78.",
        "JaamSim Development Team. (2026). JaamSim User Manual and Reference Guide (Version 2026-05). https://jaamsim.com/",
        "Law, A. M. (2015). Simulation Modeling and Analysis (5th ed.). McGraw-Hill Education. (Example 10.1; Sections 2.7, 10.2, 10.4.1; Appendix 10B Table 10.11; Problems 10.2 & 10.4, pp. 603-604).",
        "Nelson, B. L., & Matejcik, F. J. (1995). Using common random numbers for indifference-zone selection and multiple comparisons in simulation. Management Science, 41(12), 1935-1945.",
        "Welch, B. L. (1938). The significance of the difference between two means when the population variances are unequal. Biometrika, 29(3/4), 350-362.",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.first_line_indent = Cm(-1.0)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.space_after = Pt(6)
        r = p.add_run(ref)
        r.font.name = "Times New Roman"; r.font.size = Pt(11.5)

    # LAMPIRAN A: DATA MENTAH REPLIKASI PILOT (20 REPLIKASI)
    add_chapter(doc, "LAMPIRAN A\nDATA MENTAH REPLIKASI PILOT (TAHAP 1)", page_break=True)
    add_p(
        doc,
        "Tabel berikut menyajikan seluruh 20 data replikasi pilot (Tahap 1) yang dibangkitkan langsung oleh JaamSim 2026-05 untuk Soal 10.2(c) dan Soal 10.4, beserta ringkasan Tahap 2. Seluruh data lengkap Tahap 2 hingga replikasi terakhir tersimpan pada berkas .dat di folder OUTPUT dan pada empat workbook Excel di direktori EXCEL."
    )
    z_s1 = data["soal_10_2"]["part_c"]["systems"]["Zippytel"]["stage1"]
    k_s1 = data["soal_10_2"]["part_c"]["systems"]["Klunkytel"]["stage1"]
    b_r = data["soal_10_4"]["baseline"]["replications"]
    a_s1 = data["soal_10_4"]["alternatives"]["Alt A: Tambah Mesin WS 1"]["stage1"]
    b_s1 = data["soal_10_4"]["alternatives"]["Alt B: Tambah Mesin WS 2"]["stage1"]
    c_s1 = data["soal_10_4"]["alternatives"]["Alt C: Tambah Mesin WS 4"]["stage1"]

    app_rows = []
    for i in range(20):
        app_rows.append([
            str(i + 1),
            fmt_id(z_s1[i], 4), fmt_id(k_s1[i], 4),
            fmt_id(b_r[i], 4), fmt_id(a_s1[i], 4), fmt_id(b_s1[i], 4), fmt_id(c_s1[i], 4),
        ])
    add_styled_table(
        doc,
        "Data mentah 20 replikasi pilot (Tahap 1) hasil eksekusi JaamSim 2026-05 untuk Soal 10.2(c) dan Soal 10.4.",
        ["Rep", "10.2c Zippytel (mnt)", "10.2c Klunkytel (mnt)", "10.4 Baseline (jam)", "10.4 Alt A +WS1", "10.4 Alt B +WS2", "10.4 Alt C +WS4"],
        app_rows,
        col_aligns=[WD_ALIGN_PARAGRAPH.CENTER] + [WD_ALIGN_PARAGRAPH.RIGHT] * 6,
        font_size=8.5,
    )

    # LAMPIRAN B: RINGKASAN FORMULA AKTIF EXCEL
    add_chapter(doc, "LAMPIRAN B\nDOKUMENTASI FORMULA AKTIF MICROSOFT EXCEL", page_break=True)
    add_p(
        doc,
        "Seluruh empat buku kerja Excel di dalam SIMULATION_PROJECT/ telah diverifikasi melalui recalculation penuh Microsoft Excel COM dengan hasil 0 galat formula. Ringkasan formula inti yang diterapkan disajikan pada tabel berikut."
    )
    add_styled_table(
        doc,
        "Daftar formula Excel aktif yang digunakan pada keempat workbook analisis.",
        ["Workbook", "Metrik Statistik", "Formula Excel Aktif"],
        [
            ["Analysis_Paired_t.xlsx", "Rata-rata & Variansi Selisih", "=AVERAGE(D7:D11) ; =VAR.S(D7:D11)"],
            ["Analysis_Paired_t.xlsx", "Nilai Kritis t (90%, df=4)", "=T.INV.2T(G8, G12)"],
            ["Analysis_Welch_t.xlsx", "Derajat Kebebasan Welch", "=ROUND((G11^2)/((E11^2)/(E7-1)+(F11^2)/(F7-1)), 0)"],
            ["Analysis_DD_10_2.xlsx", "Kebutuhan Total Replikasi N_i", "=MAX($D$5+1, ROUNDUP(($J$5^2*D9)/($H$5^2), 0))"],
            ["Analysis_DD_10_2.xlsx", "Bobot W_i1 & Weighted Mean", "=($D$5/G9)*(1+SQRT(MAX(0,1-(G9/$D$5)*(1-(H9*$H$5^2)/($J$5^2*D9))))) ; =J9*C9+K9*I9"],
            ["Analysis_DD_10_4.xlsx", "Pemilihan Alternatif Terbaik", "=INDEX(A9:A11, MATCH(MIN(L9:L11), L9:L11, 0))"],
        ],
        col_aligns=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=8.8,
    )

    # LAMPIRAN C: CUPLIKAN KONFIGURASI .CFG & BUKTI VALIDASI .REP JAAMSIM
    add_chapter(doc, "LAMPIRAN C\nKONFIGURASI MODEL .CFG DAN BUKTI VALIDASI .REP JAAMSIM", page_break=True)
    add_p(
        doc,
        "Berikut cuplikan inti konfigurasi model JaamSim (AltB_WS2.cfg) serta kutipan langsung keluaran laporan resmi .rep hasil uji validasi satu replikasi JaamSim 2026-05 yang membuktikan ketiadaan nilai NaN, tepat 100 pelanggan terproses pada Soal 10.2, serta periode statistik 720,0 jam setelah 80 jam warm-up pada Soal 10.4."
    )

    # Ambil cuplikan asli dari file .rep hasil JaamSim
    rep_z = (PROJ_DIR / "SOAL_10_2" / "OUTPUT" / "Part_C_DD" / "Zippytel_Validation_1Rep.rep").read_text(encoding="utf-8", errors="replace")
    rep_b = (PROJ_DIR / "SOAL_10_4" / "OUTPUT" / "Baseline" / "Baseline_Validation_1Rep.rep").read_text(encoding="utf-8", errors="replace")
    z_lines = [l for l in rep_z.splitlines() if l.startswith(("WaitQueue\tNumberProcessed", "WaitQueue\tAverageQueueTime", "Zippytel_Server\tNumberProcessed"))]
    b_lines = [l for l in rep_b.splitlines() if l.startswith(("StatType1\tTotalTime", "StatType1\tNumberProcessed", "StatType1\tSampleAverage", "StatType2\tSampleAverage", "StatType3\tSampleAverage", "ResWS2\tUnitsInUseAverage"))]

    excerpt = (
        "=== BUKTI VALIDASI .REP SOAL 10.2 (Zippytel_Validation_1Rep.rep) ===\n"
        + "\n".join(z_lines)
        + "\n\n=== BUKTI VALIDASI .REP SOAL 10.4 (Baseline_Validation_1Rep.rep) ===\n"
        + "\n".join(b_lines)
        + "\n\n=== CUPLIKAN PENGATURAN INTI AltB_WS2.cfg (JAAMSIM 2026-05) ===\n"
        + "Simulation InitializationDuration { 80 h }\n"
        + "Simulation RunDuration { 720 h }\n"
        + "ResWS1 Capacity { 3 } | ResWS2 Capacity { 3 } | ResWS3 Capacity { 4 } | ResWS4 Capacity { 3 } | ResWS5 Capacity { 1 }\n"
        + "Simulation RunOutputList { { '0.30*[StatType1].SampleAverage/1[h] + 0.50*[StatType2].SampleAverage/1[h] + 0.20*[StatType3].SampleAverage/1[h]' } ... }"
    )
    add_code_block(doc, excerpt, font_size=8.2)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)
    print(f"Tersimpan: {out_docx}")


# ==============================================================================
# BUILDER SUB-REPORTS (Report_10_2.docx & Report_10_4.docx)
# ==============================================================================

def build_sub_reports(data: dict):
    # Report_10_2.docx
    d2 = Document()
    setup_styles(d2)
    configure_section_margins(d2.sections[0])
    configure_page_numbering(d2.sections[0], fmt="decimal", start=1)
    add_chapter(d2, "LAPORAN ANALISIS SOAL 10.2\nPERBANDINGAN SISTEM ZIPPYTEL vs. KLUNKYTEL", page_break=False)
    write_chapter_4_soal_10_2(d2, data, chapter_prefix="1", add_top_heading=False)
    p2 = PROJ_DIR / "SOAL_10_2" / "REPORT" / "Report_10_2.docx"
    d2.save(p2)
    print(f"Tersimpan: {p2}")

    # Report_10_4.docx
    d4 = Document()
    setup_styles(d4)
    configure_section_margins(d4.sections[0])
    configure_page_numbering(d4.sections[0], fmt="decimal", start=1)
    add_chapter(d4, "LAPORAN ANALISIS SOAL 10.4\nPENINGKATAN KAPASITAS SISTEM JOB-SHOP (SEC. 2.7)", page_break=False)
    write_chapter_5_soal_10_4(d4, data, chapter_prefix="1", add_top_heading=False)
    p4 = PROJ_DIR / "SOAL_10_4" / "REPORT" / "Report_10_4.docx"
    d4.save(p4)
    print(f"Tersimpan: {p4}")


# ==============================================================================
# WORD COM: UPDATE TOC/LOF/LOT + EKSPOR PDF + VERIFIKASI HALAMAN ISI UTAMA >= 21
# ==============================================================================

def finalize_with_word_com(docx_path: Path, pdf_path: Path):
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(str(docx_path.resolve()))
        # Pass 1: update seluruh SEQ field (nomor Gambar & Tabel) terlebih dahulu
        doc.Fields.Update()
        doc.Repaginate()
        # Pass 2: update TOC, Daftar Gambar, dan Daftar Tabel agar memuat nomor SEQ yang sudah terisi
        for toc in doc.TablesOfContents:
            toc.Update()
        for tof in doc.TablesOfFigures:
            tof.Update()
        doc.Repaginate()
        # Pass 3: sinkronkan nomor halaman akhir pada TOC/LOF/LOT
        for toc in doc.TablesOfContents:
            toc.UpdatePageNumbers()
        for tof in doc.TablesOfFigures:
            tof.UpdatePageNumbers()
        doc.Save()
        doc.ExportAsFixedFormat(str(pdf_path.resolve()), 17)
        doc.Close(SaveChanges=False)
    finally:
        word.Quit()

    pdf = pymupdf.open(pdf_path)
    total_pages = len(pdf)
    bab1_page = None
    pustaka_page = None
    for idx, page in enumerate(pdf, start=1):
        lines = [l.strip() for l in page.get_text("text").splitlines() if l.strip()]
        top_txt = " ".join(lines[:4])
        if bab1_page is None and "BAB I" in top_txt and "PENDAHULUAN" in top_txt:
            bab1_page = idx
        if bab1_page is not None and pustaka_page is None and "DAFTAR PUSTAKA" in top_txt and idx > bab1_page:
            pustaka_page = idx
    pdf.close()

    main_pages = (pustaka_page - bab1_page) if (bab1_page and pustaka_page) else 0
    print("=" * 80)
    print(f"PDF TERKOMPILASI: {pdf_path}")
    print(f"Total halaman seluruh dokumen : {total_pages} halaman")
    print(f"BAB I mulai pada halaman PDF  : {bab1_page}")
    print(f"DAFTAR PUSTAKA pada hal PDF   : {pustaka_page}")
    print(f"TOTAL ISI UTAMA (BAB I - VII) : {main_pages} halaman (target minimal: 21 halaman)")
    print("=" * 80)
    return total_pages, main_pages


def main():
    data = json.loads(JSON_PATH.read_text(encoding="utf-8"))
    # Hapus sub-report terpisah agar laporan hanya satu dokumen gabungan sesuai permintaan
    for old_sub in (
        PROJ_DIR / "SOAL_10_2" / "REPORT" / "Report_10_2.docx",
        PROJ_DIR / "SOAL_10_4" / "REPORT" / "Report_10_4.docx",
    ):
        if old_sub.exists():
            old_sub.unlink()
    combined_docx = PROJ_DIR / "FINAL_REPORT" / "Combined_Report.docx"
    combined_pdf = PROJ_DIR / "FINAL_REPORT" / "Combined_Report.pdf"
    build_combined_report(data, combined_docx)
    finalize_with_word_com(combined_docx, combined_pdf)


if __name__ == "__main__":
    main()
