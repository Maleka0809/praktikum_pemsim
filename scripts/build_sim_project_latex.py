"""
Membangun laporan gabungan LaTeX (SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.tex)
dan mengompilasinya menjadi Combined_Report.pdf menggunakan MiKTeX pdflatex.
Memuat seluruh struktur Implementation Plan (BAB I-VII >= 21 halaman isi utama)
serta seluruh 6 kriteria rubrik (Business Process, Input Analysis, Model Simulasi,
Tools, Analysis Output, dan Rekomendasi Decision Policy).
"""

import json
import subprocess
from pathlib import Path
import pymupdf


BASE_DIR = Path(__file__).resolve().parent.parent
PROJ_DIR = BASE_DIR / "SIMULATION_PROJECT"
FINAL_DIR = PROJ_DIR / "FINAL_REPORT"
JSON_PATH = PROJ_DIR / "verified_results.json"


def f_id(v, dec=4):
    return f"{v:.{dec}f}".replace(".", ",")


def build_tex(data: dict) -> str:
    s2 = data["soal_10_2"]
    pa, pb, pc = s2["part_a"], s2["part_b"], s2["part_c"]
    z_dd = pc["systems"]["Zippytel"]
    k_dd = pc["systems"]["Klunkytel"]
    val = data["validation_1rep"]

    s4 = data["soal_10_4"]
    base = s4["baseline"]
    alts = s4["alternatives"]
    a_dd = alts["Alt A: Tambah Mesin WS 1"]
    b_dd = alts["Alt B: Tambah Mesin WS 2"]
    c_dd = alts["Alt C: Tambah Mesin WS 4"]

    # Baris tabel 10.2(a)
    rows_10_2a = "\n".join(
        f"        {i+1} & {f_id(pa['X1'][i], 6)} & {f_id(pa['X2'][i], 6)} & {('+' if pa['Z'][i]>=0 else '')}{f_id(pa['Z'][i], 6)} \\\\"
        for i in range(5)
    )

    # Baris tabel 10.2(b)
    rows_10_2b = "\n".join(
        f"        {i+1} & {(f_id(pb['X1'][i], 6) if i < 5 else '---')} & {f_id(pb['X2'][i], 6)} \\\\"
        for i in range(10)
    )

    # Baris Lampiran A (20 replikasi pilot)
    z_s1 = z_dd["stage1"]
    k_s1 = k_dd["stage1"]
    b_r = base["replications"]
    a_s1 = a_dd["stage1"]
    b_s1 = b_dd["stage1"]
    c_s1 = c_dd["stage1"]
    rows_app_a = "\n".join(
        f"        {i+1} & {f_id(z_s1[i], 4)} & {f_id(k_s1[i], 4)} & {f_id(b_r[i], 4)} & {f_id(a_s1[i], 4)} & {f_id(b_s1[i], 4)} & {f_id(c_s1[i], 4)} \\\\"
        for i in range(20)
    )

    # Kutipan asli .rep validasi JaamSim
    rep_z = (PROJ_DIR / "SOAL_10_2" / "OUTPUT" / "Part_C_DD" / "Zippytel_Validation_1Rep.rep").read_text(encoding="utf-8", errors="replace")
    rep_b = (PROJ_DIR / "SOAL_10_4" / "OUTPUT" / "Baseline" / "Baseline_Validation_1Rep.rep").read_text(encoding="utf-8", errors="replace")
    z_rep_lines = "\n".join(
        l for l in rep_z.splitlines()
        if l.startswith(("WaitQueue\tNumberProcessed", "WaitQueue\tAverageQueueTime", "Zippytel_Server\tNumberProcessed"))
    )
    b_rep_lines = "\n".join(
        l for l in rep_b.splitlines()
        if l.startswith(("StatType1\tTotalTime", "StatType1\tNumberProcessed", "StatType1\tSampleAverage", "StatType2\tSampleAverage", "StatType3\tSampleAverage", "ResWS2\tUnitsInUseAverage"))
    )

    diff_dd2 = abs(z_dd["X_tilde"] - k_dd["X_tilde"])
    drop_a = base["mean"] - a_dd["X_tilde"]
    drop_b = base["mean"] - b_dd["X_tilde"]
    drop_c = base["mean"] - c_dd["X_tilde"]

    tex = r"""\documentclass[12pt,a4paper]{article}

\usepackage[utf8]{inputenc}
\usepackage[T1]{fontenc}
\usepackage[indonesian]{babel}
\usepackage[a4paper,top=2.8cm,bottom=2.5cm,left=3.0cm,right=2.5cm]{geometry}
\usepackage{amsmath,amssymb}
\usepackage{booktabs}
\usepackage{array}
\usepackage{graphicx}
\usepackage{float}
\usepackage{xcolor}
\usepackage{fancyhdr}
\usepackage{listings}
\usepackage{hyperref}

\definecolor{NavyPrimary}{HTML}{1F4E78}
\definecolor{BlueAccent}{HTML}{2F5597}
\definecolor{LightBlueBg}{HTML}{EEF4FA}
\definecolor{LightGreenBg}{HTML}{D1E7DD}
\definecolor{DarkGreen}{HTML}{0F5132}
\definecolor{CodeBg}{HTML}{F8FAFC}
\definecolor{BorderGray}{HTML}{CBD5E1}

\hypersetup{
    colorlinks=true,
    linkcolor=NavyPrimary,
    urlcolor=BlueAccent,
    citecolor=NavyPrimary,
    pdftitle={Laporan Project Kelompok Pemodelan dan Simulasi: Soal 10.2 dan 10.4},
    pdfauthor={Maleka Ghaniya, Denzel Daniels}
}

\linespread{1.35}
\setlength{\parindent}{0pt}
\setlength{\parskip}{6pt}
\setlength{\emergencystretch}{3em}

\pagestyle{fancy}
\fancyhf{}
\fancyhead[L]{\footnotesize\color{gray} Pemodelan dan Simulasi (Kelas E) --- Soal 10.2 \& Soal 10.4 (Law)}
\fancyhead[R]{\footnotesize\color{gray} JaamSim 2026-05 \& Microsoft Excel}
\fancyfoot[C]{\small\thepage}
\renewcommand{\headrulewidth}{0.4pt}

\lstset{
    basicstyle=\ttfamily\footnotesize,
    backgroundcolor=\color{CodeBg},
    frame=single,
    rulecolor=\color{BorderGray},
    breaklines=true,
    showstringspaces=false,
    tabsize=4
}

\newcommand{\bab}[2]{%
    \clearpage
    \phantomsection
    \refstepcounter{section}
    \addcontentsline{toc}{section}{\protect\numberline{}#1 --- #2}
    \begin{center}
        {\Large\bfseries\color{NavyPrimary} #1\\[4pt] #2}
    \end{center}
    \vspace{6pt}
}

\newcommand{\subbab}[2]{%
    \phantomsection
    \addcontentsline{toc}{subsection}{\protect\numberline{#1}#2}
    \vspace{6pt}\noindent{\large\bfseries\color{NavyPrimary} #1\quad #2}\par\vspace{2pt}
}

\newcommand{\infobox}[2]{%
    \par\vspace{6pt}\noindent
    \fcolorbox{NavyPrimary}{LightBlueBg}{%
        \parbox{\dimexpr\linewidth-2\fboxsep-2\fboxrule\relax}{%
            \textbf{\color{NavyPrimary}#1}\par\vspace{3pt}\small #2%
        }%
    }\par\vspace{8pt}%
}

\newcommand{\kesimpulanbox}[2]{%
    \par\vspace{6pt}\noindent
    \fcolorbox{DarkGreen}{LightGreenBg}{%
        \parbox{\dimexpr\linewidth-2\fboxsep-2\fboxrule\relax}{%
            \textbf{\color{DarkGreen}#1}\par\vspace{3pt}\small #2%
        }%
    }\par\vspace{8pt}%
}

\begin{document}

% ==============================================================================
% HALAMAN COVER (Di luar hitungan halaman isi utama)
% ==============================================================================
\begin{titlepage}
\thispagestyle{empty}
\begin{center}
    \vspace*{0.2cm}
    {\Large\bfseries\color{NavyPrimary} LAPORAN PROJECT KELOMPOK}\\[4pt]
    {\large\bfseries\color{NavyPrimary} MATA KULIAH PEMODELAN DAN SIMULASI (KELAS E)}\\[0.8cm]

    \rule{\textwidth}{1.4pt}\\[0.35cm]
    {\large\bfseries ANALISIS SIMULASI KEJADIAN DISKRIT:\\[3pt]
    PERBANDINGAN SISTEM ANTREAN ZIPPYTEL vs. KLUNKYTEL (SOAL 10.2)\\[3pt]
    DAN PENINGKATAN KAPASITAS SISTEM JOB-SHOP (SOAL 10.4)\\[3pt]
    MENGGUNAKAN JAAMSIM DAN MICROSOFT EXCEL}\\[0.35cm]
    \rule{\textwidth}{1.4pt}\\[0.5cm]

    {\small\itshape Acuan Buku Teks: Averill M. Law, Simulation Modeling and Analysis (5th Ed., hlm. 603--604)}\\[1.1cm]

    {\normalsize\bfseries Disusun Oleh Kelompok Kelas E:}\\[0.35cm]
    \begin{tabular}{clc}
        \toprule
        \textbf{No.} & \textbf{Nama Anggota} & \textbf{NRP} \\
        \midrule
        1 & Maleka Ghaniya & 5025241189 \\
        2 & Denzel Daniels & 502524228 \\
        3 & {[Anggota Kelompok 3 --- Isi Jika Ada]} & {[NRP Anggota 3]} \\
        \bottomrule
    \end{tabular}

    \vfill
    {\normalsize\bfseries\color{NavyPrimary}
    DEPARTEMEN TEKNIK INFORMATIKA\\
    FAKULTAS TEKNOLOGI ELEKTRO DAN INFORMATIKA CERDAS\\
    INSTITUT TEKNOLOGI SEPULUH NOPEMBER\\
    SURABAYA --- 2026}
\end{center}
\end{titlepage}

% ==============================================================================
% BAGIAN AWAL (Penomoran Romawi: i, ii, iii, ...)
% ==============================================================================
\pagenumbering{roman}
\setcounter{page}{1}

% ABSTRAK
\begin{center}
    {\Large\bfseries\color{NavyPrimary} ABSTRAK}
\end{center}
\vspace{4pt}
{\linespread{1.18}\selectfont
Pengambilan keputusan pada sistem stokastik kompleks seperti sistem antrean layanan dan fasilitas manufaktur \textit{job-shop} tidak dapat mengandalkan satu kali pengamatan simulasi karena variabilitas acak dapat menyesatkan peringkat alternatif. Laporan ini menyajikan pemodelan \textit{Business Process}, perancangan \textit{Input Analysis}, pembangunan dan validasi model \textit{Discrete-Event Simulation} (DES), eksperimen multi-replikasi, \textit{Output Analysis} statistik formal, serta perumusan rekomendasi \textit{Decision Policy} terhadap dua studi kasus dari buku Averill M. Law (\textit{Simulation Modeling and Analysis}, hlm. 603--604), yaitu Soal 10.2 (perbandingan sistem antrean Zippytel $M/M/1$ dan Klunkytel $M/M/2$) serta Soal 10.4 (peningkatan kapasitas mesin pada sistem \textit{job-shop} lima stasiun kerja \textit{Section 2.7}). Seluruh model dibangun dan dijalankan secara autentik di \textbf{JaamSim 2026-05}, sedangkan seluruh kalkulasi statistik dilakukan menggunakan formula aktif pada empat buku kerja \textbf{Microsoft Excel} terpisah yang terverifikasi nol galat formula.

Pada Soal 10.2, eksperimen Bagian~(a) dengan $n_1 = n_2 = 5$ replikasi independen (tanpa CRN) menghasilkan interval kepercayaan $90\%$ \textit{Paired-$t$} sebesar $[-1{,}2717;\; 4{,}4207]$ menit, dan Bagian~(b) dengan $n_1 = 5$ serta $n_2 = 10$ replikasi independen menghasilkan interval kepercayaan $90\%$ \textit{Welch-$t$} sebesar $[-3{,}3465;\; 2{,}6142]$ menit ($df = 9$); keduanya memuat nilai $0$ sehingga belum signifikan pada ukuran sampel kecil. Penerapan \textit{Dudewicz--Dalal ($\mathcal{DD}$) Procedure} pada Bagian~(c) ($n_0 = 20$, $P^* = 0{,}90$, $d^* = 0{,}40$ menit, $h_1 = 1{,}896$) memerlukan $N_1 = 133$ replikasi Zippytel dan $N_2 = 65$ replikasi Klunkytel, menghasilkan \textit{weighted sample mean} masing-masing $3{,}9732$ menit dan $3{,}7411$ menit. Klunkytel terpilih dengan rata-rata delay terendah, dengan catatan hati-hati bahwa selisih $0{,}2321$ menit masih berada di dalam \textit{indifference zone} $d^* = 0{,}40$ menit.

Pada Soal 10.4, validasi $20$ replikasi model \textit{baseline} $[3, 2, 4, 3, 1]$ dengan \textit{warm-up} $80$ jam dan pengamatan $720$ jam menghasilkan rata-rata \textit{overall average job total delay} sebesar $12{,}4718$ jam ($S = 4{,}0706$ jam) dengan utilisasi tertinggi pada WS2 ($97{,}0\%$), WS4 ($96{,}2\%$), dan WS1 ($95{,}3\%$), selaras dengan beban kerja teoritis ($99{,}0\%$, $97{,}3\%$, dan $96{,}0\%$). Prosedur $\mathcal{DD}$ ($k = 3$, $n_0 = 20$, $P^* = 0{,}90$, $d^* = 1{,}0$ jam, $h_1 = 2{,}342$) menghasilkan \textit{weighted sample mean} $10{,}3555$ jam untuk Alt~A (+WS1, $N_1 = 186$), $8{,}0321$ jam untuk Alt~B (+WS2, $N_2 = 23$), dan $9{,}3348$ jam untuk Alt~C (+WS4, $N_3 = 110$). Penambahan $1$ mesin di WS2 terpilih tegas sebagai rekomendasi \textit{decision policy} terbaik dengan keunggulan $1{,}30$ jam ($> d^* = 1{,}0$ jam) di atas WS4, membalikkan temuan tentatif satu replikasi pada \textit{Section 2.7.3}.

\textbf{Kata Kunci:} \textit{Discrete-Event Simulation}, JaamSim, Microsoft Excel, \textit{Business Process}, \textit{Input Analysis}, \textit{Paired-$t$}, \textit{Welch-$t$}, \textit{Dudewicz--Dalal Procedure}, \textit{Decision Policy}, \textit{Job-Shop}.
}

% KATA PENGANTAR
\clearpage
\begin{center}
    {\Large\bfseries\color{NavyPrimary} KATA PENGANTAR}
\end{center}
\vspace{6pt}
Puji syukur ke hadirat Tuhan Yang Maha Esa atas rahmat dan karunia-Nya sehingga laporan proyek kelompok mata kuliah Pemodelan dan Simulasi (Kelas E) ini dapat diselesaikan dengan baik sesuai rencana implementasi yang telah ditetapkan. Laporan ini disusun untuk mengkaji pemodelan sistem antrean layanan dan sistem manufaktur \textit{job-shop} berdasarkan Soal 10.2 dan Soal 10.4 dari buku referensi utama Averill M. Law, \textit{Simulation Modeling and Analysis}.

Dalam penyusunan laporan ini, tim penyusun menjunjung tinggi keterlacakan data dan reproduktibilitas eksperimen. Seluruh model dibangun dan dieksekusi langsung melalui perangkat lunak \textbf{JaamSim 2026-05}, seluruh data replikasi mentah tersimpan terpisah dalam berkas \texttt{.dat} dan laporan validasi \texttt{.rep} yang terverifikasi bebas dari nilai \texttt{NaN}, serta seluruh perhitungan statistik dibangun menggunakan formula aktif pada empat buku kerja \textbf{Microsoft Excel} tanpa angka tempelan. Pembahasan juga disusun menyeluruh mencakup penjelasan \textit{Business Process}, \textit{Input Analysis}, arsitektur model simulasi, perangkat lunak (\textit{tools}), \textit{Output Analysis}, hingga perumusan rekomendasi \textit{Decision Policy} beserta alternatif kebijakannya.

Tim penyusun menyampaikan terima kasih kepada dosen pengampu mata kuliah Pemodelan dan Simulasi atas bimbingan yang diberikan, serta kepada seluruh rekan kelompok atas kolaborasi dalam pemodelan, validasi silang, dan penulisan dokumentasi. Kritik dan saran yang membangun sangat diharapkan demi penyempurnaan di masa mendatang.

\vspace{1.2cm}
\begin{flushright}
Surabaya, Desember 2026\\[1.2cm]
\textbf{Tim Penyusun Kelompok Kelas E}
\end{flushright}

% DAFTAR ISI, DAFTAR GAMBAR, DAFTAR TABEL
\clearpage
\tableofcontents
\clearpage
\listoffigures
\vspace{10pt}
\listoftables

% ==============================================================================
% ISI UTAMA (BAB I - BAB VII, Nomor Halaman Arab mulai dari 1)
% ==============================================================================
\clearpage
\pagenumbering{arabic}
\setcounter{page}{1}

% ==============================================================================
% BAB I — PENDAHULUAN
% ==============================================================================
\bab{BAB I}{PENDAHULUAN}

\subbab{1.1}{Latar Belakang}
Sistem layanan publik, jaringan pusat layanan telekomunikasi, maupun lantai produksi manufaktur modern beroperasi dalam lingkungan penuh ketidakpastian yang dipicu oleh kedatangan pelanggan atau pesanan kerja yang acak, variasi waktu pemrosesan mesin, serta keterbatasan kapasitas sumber daya. Ketika sistem melibatkan banyak stasiun kerja dengan rute aliran produk yang saling bersilangan dan antrean bersama, metode analitis tertutup dari teori antrean klasik sering tidak lagi mencukupi untuk mengestimasi perilaku transien maupun kondisi tunak (\textit{steady-state}) secara presisi. Dalam situasi inilah \textit{Discrete-Event Simulation} (DES) berperan sebagai instrumen rekayasa keputusan yang memungkinkan analisis performa berbagai skenario kebijakan sebelum investasi fisik dilakukan.

Walaupun simulasi mampu merepresentasikan sistem nyata secara rinci, luaran dari simulasi stokastik merupakan peubah acak yang berfluktuasi dari satu replikasi ke replikasi berikutnya. Sebagaimana ditegaskan oleh Averill M. Law melalui \textit{Example 10.1}, keputusan yang diambil berdasarkan satu kali eksekusi simulasi atau jumlah replikasi terlalu sedikit memiliki risiko kekeliruan seleksi yang tinggi: konfigurasi yang sejatinya kurang optimal dapat tampak lebih unggul semata-mata akibat derau acak. Oleh karena itu, perbandingan antar-alternatif sistem wajib dilengkapi rancangan eksperimen terkendali serta analisis statistik formal berupa interval kepercayaan (\textit{confidence interval}) dan prosedur seleksi dua tahap (\textit{ranking-and-selection}).

Laporan gabungan ini menerapkan kerangka lengkap studi simulasi—mencakup pemetaan \textit{Business Process}, \textit{Input Analysis}, pemodelan simulasi, pemanfaatan \textit{tools} (JaamSim 2026-05 dan Microsoft Excel), \textit{Output Analysis}, serta rekomendasi \textit{Decision Policy}—pada dua studi kasus klasik dari buku Averill M. Law (\textit{Simulation Modeling and Analysis}, hlm. 603--604), yaitu \textbf{Soal 10.2} mengenai perbandingan dua sistem antrean (Zippytel $M/M/1$ vs. Klunkytel $M/M/2$) dan \textbf{Soal 10.4} mengenai keputusan penambahan satu unit mesin pada sistem manufaktur \textit{job-shop} lima stasiun kerja.

\subbab{1.2}{Rumusan Masalah Soal 10.2}
Mengacu pada \textit{Example 10.1} dan Soal 10.2 pada halaman 603 buku Law, rumusan masalah untuk studi kasus pertama meliputi:
\begin{enumerate}
    \item Bagaimana memetakan proses bisnis layanan dan membangun model simulasi tervalidasi bagi sistem Zippytel ($M/M/1$) dan Klunkytel ($M/M/2$) di JaamSim pada kondisi awal kosong dan \textit{idle} untuk mengukur rata-rata waktu tunggu $100$ pelanggan pertama?
    \item Bagaimana menyusun dan menafsirkan interval kepercayaan $90\%$ hampiran bagi selisih ekspektasi $\zeta = d_Z(100) - d_K(100)$ menggunakan pendekatan \textit{Paired-$t$} ($n_1 = n_2 = 5$ independen) serta pendekatan \textit{Welch-$t$} ($n_1 = 5$, $n_2 = 10$ independen)?
    \item Sistem manakah yang dipilih sebagai arsitektur layanan terbaik oleh \textit{Dudewicz--Dalal ($\mathcal{DD}$) Procedure} pada parameter $k = 2$, $n_0 = 20$, $P^* = 0{,}90$, dan $d^* = 0{,}40$ menit, serta bagaimana implikasi kebijakannya apabila selisih berada di dalam \textit{indifference zone}?
\end{enumerate}

\subbab{1.3}{Rumusan Masalah Soal 10.4}
Mengacu pada model \textit{job-shop} \textit{Section 2.7} dan Soal 10.4 pada halaman 604 buku Law, rumusan masalah untuk studi kasus kedua meliputi:
\begin{enumerate}
    \item Bagaimana menjelaskan \textit{business process} manufaktur \textit{job-shop}, melakukan \textit{input analysis}, serta memvalidasi model \textit{baseline} $[3, 2, 4, 3, 1]$ di JaamSim pada kondisi \textit{steady-state} (\textit{warm-up} $80$ jam dan pengamatan $720$ jam)?
    \item Stasiun kerja manakah di antara WS1, WS2, dan WS4 yang direkomendasikan untuk memperoleh tambahan $1$ unit mesin berdasarkan Prosedur $\mathcal{DD}$ ($n_0 = 20$, $P^* = 0{,}90$, $d^* = 1$ jam) dengan ukuran performa \textit{steady-state expected overall average job total delay}?
    \item Bagaimana perbandingan rekomendasi Prosedur $\mathcal{DD}$ terhadap hasil satu replikasi pada akhir \textit{Section 2.7.3}, serta bagaimana rekomendasi \textit{decision policy} dan rancangan studi dapat ditingkatkan berdasarkan moral \textit{Example 10.1}?
\end{enumerate}

\subbab{1.4}{Tujuan Pengerjaan}
Tujuan pelaksanaan proyek kelompok ini adalah: (1) memetakan alur proses bisnis dan kebutuhan \textit{input analysis} secara sistematis untuk sistem layanan antrean maupun manufaktur \textit{job-shop}; (2) membangun, memvalidasi, dan menjalankan model simulasi kejadian diskrit di JaamSim 2026-05 dengan keluaran mentah \texttt{.dat}/\texttt{.rep} terpisah dan bebas \texttt{NaN}; (3) mengolah seluruh hasil replikasi melalui empat workbook Microsoft Excel berformula aktif yang terverifikasi nol galat formula; serta (4) merumuskan rekomendasi \textit{decision policy} yang objektif, reproduktif, dan didukung inferensi statistik formal.

\subbab{1.5}{Batasan dan Asumsi}
Batasan dan asumsi yang diterapkan agar model selaras dengan buku acuan Law adalah: (1) seluruh parameter distribusi kedatangan, waktu layanan, probabilitas bauran produk, rute stasiun, dan kapasitas mesin diambil persis dari \textit{Example 10.1} dan \textit{Section 2.7}; (2) kapasitas antrean (\textit{buffer}) pada seluruh stasiun dianggap tidak terbatas dengan disiplin layanan FIFO tanpa pembatalan (\textit{balking}/\textit{reneging}); (3) waktu perpindahan fisik \textit{job} antar-workstation dan waktu \textit{setup} mesin diasumsikan nol; (4) seluruh replikasi antar-sistem, antar-alternatif, dan antar-tahap dijalankan secara independen tanpa \textit{Common Random Numbers} (CRN) agar memenuhi syarat independensi \textit{Welch-$t$} dan Prosedur $\mathcal{DD}$; serta (5) kerusakan mesin (\textit{downtime}), jadwal \textit{shift} operator, dan biaya akuisisi mesin berada di luar model inti dan dianalisis pada bagian kebijakan dan saran pengembangan.

% ==============================================================================
% BAB II — LANDASAN TEORI
% ==============================================================================
\bab{BAB II}{LANDASAN TEORI}

\subbab{2.1}{Discrete-Event Simulation}
\textit{Discrete-Event Simulation} (DES) merupakan teknik pemodelan sistem dinamis stokastik di mana perubahan variabel keadaan sistem (\textit{state variables}) hanya terjadi pada titik-titik waktu diskrit ketika suatu kejadian (\textit{event}) berlangsung, misalnya kedatangan entitas, perebutan sumber daya mesin, atau penyelesaian pemrosesan (Law, 2015; Banks dkk., 2010). Mesin simulasi mengelola urutan kronologis melalui mekanisme \textit{next-event time advance}: jam simulasi meloncat langsung ke kejadian paling awal di dalam \textit{Future Event List} (FEL) tanpa perlu memindai selang waktu kosong.

Berdasarkan karakter berakhirnya pengamatan, simulasi diklasifikasikan menjadi dua kategori. Pertama, \textbf{simulasi \textit{terminating}}, yaitu simulasi yang memiliki kejadian penghenti alami yang terdefinisi jelas—seperti Soal 10.2 yang berakhir setelah tepat $100$ pelanggan pertama menyelesaikan waktu tunggunya mulai dari sistem kosong dan \textit{idle}. Kedua, \textbf{simulasi \textit{non-terminating} (\textit{steady-state})}, yaitu simulasi yang bertujuan mengestimasi karakteristik jangka panjang suatu sistem kontinu tanpa kondisi henti alami, seperti lantai produksi \textit{job-shop} pada Soal 10.4 yang memerlukan pembuangan periode transien awal (\textit{warm-up}).

\subbab{2.2}{Sistem Antrean $M/M/1$ dan $M/M/2$}
Dalam notasi Kendall, model antrean $M/M/s$ mendeskripsikan proses kedatangan Poisson (waktu antar-kedatangan eksponensial berlaju $\lambda$), waktu pelayanan eksponensial berlaju $\mu$ per server, serta $s$ server identik yang dilayani oleh satu antrean tunggal berdisiplin FIFO. Syarat kestabilan jangka panjang adalah intensitas trafik (utilisasi) memenuhi $\rho = \lambda / (s\mu) < 1$. Pada \textit{Example 10.1}, sistem Zippytel ($s = 1$, $\lambda = 1$ pelanggan/menit, $\mu = 1/0{,}9$ per menit) dan sistem Klunkytel ($s = 2$, $\lambda = 1$ pelanggan/menit, $\mu = 1/1{,}8$ per menit per server) memiliki intensitas trafik identik sebesar $\rho = 0{,}90$.

Secara analitis pada kondisi tunak (\textit{steady-state}), rata-rata waktu tunggu dalam antrean bagi sistem $M/M/1$ diberikan oleh:
\begin{equation}
    W_{q,\,M/M/1} = \frac{\rho}{\mu(1 - \rho)} = \frac{0{,}90}{(1/0{,}90)(0{,}10)} = 8{,}10\text{ menit}.
\end{equation}
Untuk sistem $M/M/2$ dengan $\rho = 0{,}90$, probabilitas suatu pelanggan harus mengantre (formula Erlang-C) adalah $P_Q = \frac{(2\rho)^2 / (2!(1-\rho))}{1 + 2\rho + (2\rho)^2/(2!(1-\rho))} = \frac{16{,}2}{19{,}0} \approx 0{,}8526$, sehingga waktu tunggu \textit{steady-state} adalah $W_{q,\,M/M/2} = \frac{P_Q}{2\mu(1-\rho)} \approx 7{,}67$ menit. Akan tetapi, Soal 10.2 mengevaluasi ukuran performa transien untuk $100$ pelanggan pertama dari kondisi awal kosong sehingga antrean belum mencapai kesetimbangan penuh, dengan nilai teoritis acuan $d_Z(100) = 4{,}13$ menit dan $d_K(100) = 3{,}70$ menit ($\zeta = 0{,}43$ menit).

\subbab{2.3}{Distribusi Eksponensial dan Erlang-2/Gamma}
Distribusi eksponensial berparameter rata-rata $\beta > 0$ memiliki fungsi kepadatan probabilitas $f(x) = \frac{1}{\beta}e^{-x/\beta}$ untuk $x \ge 0$, dengan variansi $\sigma^2 = \beta^2$ dan koefisien variasi $\text{CV} = \sigma/\beta = 1$. Sifat tanpa ingatan (\textit{memoryless property}) menjadikannya model standar bagi interval antar-kedatangan acak proses Poisson. Namun, untuk durasi pemesinan di industri manufaktur, distribusi eksponensial kurang realistis karena densitas maksimumnya berada pada nilai mendekati nol.

Oleh sebab itu, model \textit{job-shop} Law \textit{Section 2.7} memakai distribusi \textbf{2-Erlang}, yakni kasus khusus distribusi Gamma dengan parameter bentuk (\textit{shape}) $m = 2$ dan skala $\theta = \beta/2$:
\begin{equation}
    f(x) = \frac{4x}{\beta^2}\exp\!\left(-\frac{2x}{\beta}\right), \qquad x \ge 0,
\end{equation}
yang ekuivalen dengan jumlah dua peubah acak eksponensial independen berata-rata $\beta/2$. Distribusi ini memiliki rata-rata $\beta$, variansi $\beta^2/2$, dan $\text{CV} = 1/\sqrt{2} \approx 0{,}707$, sehingga lebih stabil dan memusat di sekitar waktu proses normal. Di JaamSim, distribusi 2-Erlang diimplementasikan eksak melalui objek \texttt{GammaDistribution} dengan \texttt{Shape = 2} dan \texttt{Mean = $\beta$}.

\subbab{2.4}{Replikasi dan Confidence Interval}
Apabila dijalankan $n$ replikasi independen dan identik (\textit{i.i.d.}) yang menghasilkan observasi $X_1, X_2, \dots, X_n$ bagi ukuran performa ber-ekspektasi $\mu$, estimasi titik dan variansi sampel tak bias dihitung sebagai:
\begin{equation}
    \bar{X}(n) = \frac{1}{n}\sum_{j=1}^{n} X_j, \qquad
    S^2(n) = \frac{1}{n-1}\sum_{j=1}^{n}\left(X_j - \bar{X}(n)\right)^2.
\end{equation}
Interval kepercayaan $(1 - \alpha)\times 100\%$ hampiran untuk $\mu$ diberikan oleh:
\begin{equation}
    \text{CI}_{1-\alpha}(\mu) = \bar{X}(n) \pm t_{n-1,\,1-\alpha/2}\sqrt{\frac{S^2(n)}{n}}.
\end{equation}
Lebar paruh interval (\textit{half-width}) mengecil sebanding dengan $1/\sqrt{n}$. Bila membandingkan dua sistem melalui selisih $\zeta = \mu_1 - \mu_2$, keberadaan nilai $0$ di dalam interval kepercayaan menandakan belum cukup bukti statistik pada tingkat kepercayaan $(1-\alpha)$ untuk menyimpulkan adanya perbedaan signifikan.

\subbab{2.5}{Paired-$t$ dan Welch-$t$}
Untuk membandingkan dua sistem dengan jumlah replikasi sama ($n_1 = n_2 = n$), metode \textbf{Paired-$t$} membentuk selisih berpasangan $Z_j = X_{1j} - X_{2j}$ ($j = 1, \dots, n$), lalu menghitung:
\begin{equation}
    \bar{Z}(n) = \frac{1}{n}\sum_{j=1}^{n} Z_j, \qquad
    S_Z^2(n) = \frac{1}{n-1}\sum_{j=1}^{n}\left(Z_j - \bar{Z}(n)\right)^2, \qquad
    \text{CI}_{1-\alpha}(\zeta) = \bar{Z}(n) \pm t_{n-1,\,1-\alpha/2}\sqrt{\frac{S_Z^2(n)}{n}}.
\end{equation}
Metode \textit{Paired-$t$} valid meskipun variansi kedua sistem berbeda maupun ketika simulasi dilakukan secara independen tanpa \textit{Common Random Numbers} (CRN), meskipun tanpa CRN derajat kebebasannya lebih kecil ($n-1$) dibanding pendekatan dua sampel bebas.

Apabila ukuran sampel berbeda ($n_1 \neq n_2$) dan variansi tidak diasumsikan sama pada dua sampel independen, digunakan pendekatan \textbf{Welch-$t$} (\textit{modified two-sample-$t$}, Welch 1938; Law 2015) dengan derajat kebebasan hampiran Welch--Satterthwaite $\hat{f}$ dibulatkan ke bilangan bulat terdekat:
\begin{equation}
    \hat{f} = \frac{\left(\dfrac{S_1^2(n_1)}{n_1} + \dfrac{S_2^2(n_2)}{n_2}\right)^2}
    {\dfrac{\left(S_1^2(n_1)/n_1\right)^2}{n_1 - 1} + \dfrac{\left(S_2^2(n_2)/n_2\right)^2}{n_2 - 1}},
\end{equation}
\begin{equation}
    \text{CI}_{1-\alpha}(\zeta) = \left(\bar{X}_1(n_1) - \bar{X}_2(n_2)\right) \pm t_{\text{round}(\hat{f}),\,1-\alpha/2}\sqrt{\frac{S_1^2(n_1)}{n_1} + \frac{S_2^2(n_2)}{n_2}}.
\end{equation}

\subbab{2.6}{Dudewicz--Dalal ($\mathcal{DD}$) Procedure}
Untuk memilih sistem terbaik di antara $k \ge 2$ alternatif yang variansinya tidak diketahui dan tidak diasumsikan sama, Dudewicz dan Dalal (1975) merumuskan prosedur seleksi dua tahap berbasis \textit{indifference-zone}. Peneliti menentukan probabilitas seleksi benar minimal $P^* \in (1/k,\, 1)$ dan ambang selisih praktis bermakna $d^* > 0$. Prosedur menjamin $\mathbb{P}(\text{Seleksi Benar}) \ge P^*$ bilamana selisih ekspektasi sejati antara sistem terbaik dan terbaik kedua sekurang-kurangnya $d^*$.

Pada \textbf{Tahap 1}, dijalankan $n_0 \ge 2$ replikasi pilot independen per sistem untuk memperoleh $\bar{X}_i^{(1)}(n_0)$ dan $S_i^2(n_0)$. Dengan konstanta kritis $h_1$ dari Tabel 10.4 / Tabel 10.11 Appendix 10B Law, kebutuhan total replikasi $N_i$ setiap sistem adalah:
\begin{equation}
    N_i = \max\!\left\{ n_0 + 1,\; \left\lceil \frac{h_1^2\,S_i^2(n_0)}{(d^*)^2} \right\rceil \right\}.
\end{equation}
Pada \textbf{Tahap 2}, dijalankan $N_i - n_0$ replikasi tambahan independen bagi masing-masing sistem untuk memperoleh $\bar{X}_i^{(2)}(N_i - n_0)$. Bobot $W_{i1}$, $W_{i2}$, dan rata-rata tertimbang $\tilde{X}_i(N_i)$ dihitung melalui:
\begin{equation}
    W_{i1} = \frac{n_0}{N_i}\!\left[ 1 + \sqrt{1 - \frac{N_i}{n_0}\!\left(1 - \frac{(N_i - n_0)(d^*)^2}{h_1^2\,S_i^2(n_0)}\right)} \right],
\end{equation}
\begin{equation}
    W_{i2} = 1 - W_{i1}, \qquad \tilde{X}_i(N_i) = W_{i1}\bar{X}_i^{(1)}(n_0) + W_{i2}\bar{X}_i^{(2)}(N_i - n_0).
\end{equation}
Untuk tujuan minimisasi waktu tunggu, sistem dengan $\tilde{X}_i(N_i)$ terkecil dipilih sebagai kandidat terbaik. Apabila selisih teramati lebih kecil dari $d^*$, kedua sistem secara praktis berada di dalam \textit{indifference zone} sehingga interpretasi keunggulan harus disampaikan secara hati-hati.

\subbab{2.7}{Warm-up, Steady-State, Utilization, dan Job-Shop}
Sistem manufaktur \textit{job-shop} terdiri atas beberapa stasiun kerja berkapasitas mesin paralel yang dikunjungi berbagai jenis produk dengan urutan rute berbeda. Karena simulasi dimulai dari kondisi lantai produksi kosong, pengamatan awal mengalami bias transien ke bawah (\textit{initialization bias}). Metode \textit{replication/deletion} mengatasi bias tersebut dengan membuang data selama periode \textit{warm-up} $l$ ($80$ jam pada Soal 10.4) dan mengumpulkan statistik hanya pada periode pengamatan berikutnya ($720$ jam). Utilisasi rata-rata suatu stasiun kerja $k$ didefinisikan sebagai $\hat{\rho}_k = \text{UnitsInUseAverage}_k / m_k$, yang berfungsi ganda sebagai metrik validasi model terhadap beban kerja teoritis serta indikator utama lokasi \textit{bottleneck}.

% ==============================================================================
% BAB III — METODOLOGI, INPUT ANALYSIS, DAN TOOLS
% ==============================================================================
\bab{BAB III}{METODOLOGI, INPUT ANALYSIS, DAN TOOLS}

\subbab{3.1}{Sumber Parameter dan Input Analysis yang Diperlukan}
\textit{Input Analysis} merupakan tahapan fundamental dalam studi simulasi untuk memetakan seluruh sumber keacakan (\textit{randomness}) dari sistem nyata menjadi distribusi probabilitas masukan yang valid secara statistik. Pada implementasi di industri nyata, \textit{Input Analysis} terdiri atas empat langkah utama: (1) pengumpulan data historis operasional (waktu antar-kedatangan pesanan, proporsi bauran produk, serta catatan waktu pemrosesan tiap operasi); (2) pemeriksaan independensi dan stasioneritas data melalui plot deret waktu dan uji autokorelasi; (3) pemilihan keluarga distribusi teoretis beserta estimasi parameternya (\textit{Maximum Likelihood Estimation} / \textit{Method of Moments}); serta (4) uji kecocokan distribusi (\textit{Goodness-of-Fit}) menggunakan uji Chi-Square, Kolmogorov--Smirnov (K--S), atau Anderson--Darling yang dikonfirmasi dengan histogram dan Q--Q plot.

Dalam proyek ini, hasil spesifikasi distribusi masukan bersumber langsung dari \textit{benchmark} buku Averill M. Law (\textit{Simulation Modeling and Analysis}, Edisi ke-5). Pada Soal 10.2 (\textit{Example 10.1}, hlm. 603) diperlukan dua masukan stokastik, yaitu waktu antar-kedatangan Eksponensial (mean $1{,}0$ menit, $\text{CV} = 1$, proses Poisson) dan waktu pelayanan Eksponensial ($0{,}9$ menit pada Zippytel; $1{,}8$ menit/server pada Klunkytel). Pada Soal 10.4 (\textit{Section 2.7}, hlm. 604) diperlukan tiga kelompok masukan stokastik: (a) waktu antar-kedatangan \textit{job} berdistribusi Eksponensial mean $0{,}25$ jam ($4$ \textit{job}/jam); (b) distribusi diskrit bauran produk untuk Tipe 1 ($0{,}30$), Tipe 2 ($0{,}50$), dan Tipe 3 ($0{,}20$); serta (c) $12$ distribusi waktu pemesinan berdistribusi 2-Erlang (Gamma dengan \texttt{Shape = 2}, $\text{CV} = 0{,}707$) karena durasi pemesinan manufaktur lebih terkonsentrasi di sekitar rata-ratanya dibanding distribusi eksponensial. Konstanta kritis Prosedur $\mathcal{DD}$ diambil dari Table 10.4 / Table 10.11 Appendix 10B ($h_1 = 1{,}896$ untuk $k=2$ dan $h_1 = 2{,}342$ untuk $k=3$ pada $P^* = 0{,}90$, $n_0 = 20$).

\begin{table}[H]
\centering
\small
\caption{Ringkasan \textit{Input Analysis}: pemetaan variabel acak, distribusi, parameter, dan objek JaamSim.}
\begin{tabular}{clll}
\toprule
\textbf{Kasus} & \textbf{Variabel Masukan Stokastik} & \textbf{Distribusi \& Parameter} & \textbf{Objek JaamSim} \\
\midrule
10.2 & Waktu antar-kedatangan pelanggan & Eksponensial (mean $1{,}0$ menit) & \texttt{ExponentialDistribution} \\
10.2 & Waktu pelayanan Zippytel / Klunkytel & Eksponensial ($0{,}9$ mnt / $1{,}8$ mnt) & \texttt{ExponentialDistribution} \\
10.4 & Waktu antar-kedatangan \textit{job} pabrik & Eksponensial (mean $0{,}25$ jam) & \texttt{ExponentialDistribution} \\
10.4 & Bauran produk (\textit{Job Type} 1, 2, 3) & Diskrit ($0{,}30;\; 0{,}50;\; 0{,}20$) & \texttt{DiscreteDistribution} \\
10.4 & Waktu proses $12$ operasi di WS1--WS5 & 2-Erlang / Gamma (\texttt{Shape = 2}) & \texttt{GammaDistribution} \\
\bottomrule
\end{tabular}
\end{table}

\subbab{3.2}{JaamSim sebagai Alat Pemodelan dan Simulasi}
\textbf{JaamSim 2026-05} dipilih sebagai perangkat lunak utama pemodelan dan eksekusi \textit{Discrete-Event Simulation}. JaamSim menyediakan pustaka blok \textit{Process Flow} lengkap (\texttt{EntityGenerator}, \texttt{Queue}, \texttt{Server}, \texttt{Resource}, \texttt{Seize}, \texttt{EntityDelay}, \texttt{Release}, \texttt{Assign}, \texttt{Branch}, \texttt{Statistics}, \texttt{EntitySink}) serta distribusi probabilitas eksak. Keunggulan utamanya meliputi: (1) seluruh model tersimpan dalam berkas teks \texttt{.cfg} yang transparan dan mudah diaudit; (2) dukungan bawaan terhadap \textit{Multiple Runs} dengan kontrol \texttt{GlobalSubstreamSeed} eksplisit dan \texttt{InitializationDuration} untuk periode \textit{warm-up}; serta (3) eksekusi mode \textit{headless} (\texttt{-h}) yang mengekspor keluaran mentah per replikasi (\texttt{.dat}) dan laporan validasi terperinci (\texttt{.rep}) secara cepat dan reproduktif.

\subbab{3.3}{Microsoft Excel sebagai Alat Analisis Statistik}
\textbf{Microsoft Excel} (Office 16.0) digunakan khusus untuk pengolahan \textit{Output Analysis} pasca-simulasi. Sesuai struktur proyek pada \textit{Implementation Plan}, analisis dipisahkan ke dalam empat buku kerja khusus: \texttt{Analysis\_Paired\_t.xlsx}, \texttt{Analysis\_Welch\_t.xlsx}, dan \texttt{Analysis\_DD\_10\_2.xlsx} pada \texttt{SOAL\_10\_2/EXCEL/}, serta \texttt{Analysis\_DD\_10\_4.xlsx} pada \texttt{SOAL\_10\_4/EXCEL/}. Seluruh perhitungan memakai formula Excel aktif (\texttt{AVERAGE}, \texttt{VAR.S}, \texttt{STDEV.S}, \texttt{COUNT}, \texttt{ROUND}, \texttt{ROUNDUP}, \texttt{MAX}, \texttt{MIN}, \texttt{SQRT}, \texttt{T.INV.2T}, \texttt{IF}, dan \texttt{INDEX/MATCH}) yang terhubung langsung ke kolom data mentah replikasi JaamSim.

\subbab{3.4}{Alur Umum Penelitian dan Struktur Proyek}
Pengerjaan mengikuti enam tahap sistematis terpisah untuk Soal 10.2 dan Soal 10.4: (1) pemetaan \textit{business process} dan \textit{input analysis} dari buku Law; (2) pembangunan model \texttt{.cfg} di JaamSim; (3) validasi 1-replikasi (\texttt{.rep}) untuk memastikan 0 \texttt{NaN} dan kebenaran logika; (4) eksekusi eksperimen replikasi independen (Paired-$t$, Welch-$t$, Tahap 1 Pilot $\mathcal{DD}$, dan Tahap 2 Tambahan $\mathcal{DD}$) dengan penyimpanan berkas \texttt{.dat} terpisah; (5) impor data mentah ke empat workbook Excel berformula aktif dengan verifikasi 0 galat; serta (6) penyusunan grafik, perbandingan terhadap buku Law, perumusan \textit{decision policy}, dan penulisan laporan gabungan tunggal.

\begin{table}[H]
\centering
\small
\caption{Struktur folder \texttt{SIMULATION\_PROJECT/} dan pembagian tugas tim.}
\begin{tabular}{lll}
\toprule
\textbf{Direktori / Peran} & \textbf{Cakupan Berkas Utama} & \textbf{Tanggung Jawab} \\
\midrule
\texttt{SOAL\_10\_2/} (Anggota 1) & \texttt{MODEL/*.cfg}, \texttt{OUTPUT/Part\_A..C/*.dat}, \texttt{EXCEL/*.xlsx} & Pemodelan \& eksperimen Zippytel--Klunkytel. \\
\texttt{SOAL\_10\_4/} (Anggota 2) & \texttt{MODEL/*.cfg}, \texttt{OUTPUT/*/*.dat}, \texttt{Analysis\_DD\_10\_4.xlsx} & Pemodelan baseline \& 3 alternatif Job-Shop. \\
\texttt{FINAL\_REPORT/} (Anggota 3) & \texttt{Combined\_Report.tex}, \texttt{Combined\_Report.pdf}, \texttt{figures/} & Audit Excel, visualisasi, integrasi laporan. \\
\bottomrule
\end{tabular}
\end{table}

\subbab{3.5}{Prosedur Validasi dan Pengendalian Data}
Empat lapis pengendalian mutu (\textit{quality control}) diterapkan sesuai Bagian 23 dan 26 \textit{Implementation Plan}: (1) penempatan blok \texttt{RunOutputList} di akhir berkas \texttt{.cfg} agar seluruh \texttt{UnitType} (\texttt{TimeUnit}) telah terdefinisi saat ekspresi dievaluasi; (2) pengecekan programatis seluruh berkas \texttt{.dat} untuk menjamin $0$ nilai \texttt{NaN}/\texttt{Inf}, tepat $100$ pelanggan pada Soal 10.2, dan tepat $720$ jam periode statistik pasca-\textit{warm-up} $80$ jam pada Soal 10.4; (3) pengaturan pasangan \texttt{RandomSeed} dan \textit{offset} \texttt{GlobalSubstreamSeed} saling lepas antar-eksperimen dan antar-tahap; serta (4) audit otomatis seluruh empat workbook melalui Microsoft Excel COM (\texttt{CalculateFullRebuild}) yang mengonfirmasi $0$ galat formula dan selisih numerik $< 10^{-14}$ terhadap kalkulasi pembanding.

% ==============================================================================
% BAB IV — IMPLEMENTASI DAN ANALISIS SOAL 10.2
% ==============================================================================
\bab{BAB IV}{IMPLEMENTASI DAN ANALISIS SOAL 10.2}

\subbab{4.1}{Deskripsi Soal 10.2, Business Process Layanan, dan Ukuran Performa}
Dari sudut pandang \textbf{\textit{Business Process} layanan pelanggan}, Soal 10.2 (\textit{Example 10.1} Law, hlm. 603) memodelkan proses bisnis pusat layanan pelanggan (\textit{service/call center}) pada dua opsi desain kapasitas: \textbf{Zippytel} dan \textbf{Klunkytel}. Alur proses bisnis berlangsung linier: permintaan pelanggan tiba secara acak, masuk ke antrean tunggal berdisiplin FIFO apabila seluruh server sedang sibuk, memperoleh pelayanan hingga tuntas, lalu meninggalkan sistem. Perbedaan strategis kedua opsi terletak pada konfigurasi sumber daya: Zippytel mengandalkan satu server berkecepatan tinggi ($M/M/1$, mean layanan $0{,}9$ menit), sedangkan Klunkytel mengoperasikan dua server paralel berkecepatan separuh ($M/M/2$, mean layanan $1{,}8$ menit/server) yang berbagi satu antrean FIFO bersama. Meskipun total kapasitas terpasang keduanya identik ($\rho = 0{,}90$), konfigurasi dua server paralel menawarkan efek penggabungan kapasitas (\textit{resource pooling}) dan ketahanan terhadap gangguan tunggal.

Kedua sistem dimulai dari kondisi kosong dan seluruh server \textit{idle}. Ukuran performa yang dicatat per replikasi adalah rata-rata waktu tunggu antrean (\textit{delay in queue}) untuk \textbf{$100$ pelanggan pertama}, dinotasikan $X_{1j}$ (Zippytel) dan $X_{2j}$ (Klunkytel), dengan parameter selisih $\zeta = d_Z(100) - d_K(100)$. Sebagai pemeriksaan kewajaran, \textit{Example 10.1} buku Law memberikan nilai acuan teoritis $d_Z(100) = 4{,}13$ menit, $d_K(100) = 3{,}70$ menit, dan $\zeta = 0{,}43$ menit.

\begin{table}[H]
\centering
\small
\caption{Spesifikasi parameter sistem Zippytel dan Klunkytel (\textit{Example 10.1} Law).}
\begin{tabular}{lll}
\toprule
\textbf{Parameter Sistem} & \textbf{Zippytel ($M/M/1$)} & \textbf{Klunkytel ($M/M/2$)} \\
\midrule
Model antrean & $M/M/1$ & $M/M/2$ \\
Jumlah pelanggan diukur & $100$ pelanggan pertama & $100$ pelanggan pertama \\
Waktu antar-kedatangan & Eksponensial (mean $1{,}0$ menit) & Eksponensial (mean $1{,}0$ menit) \\
Jumlah server aktif & $1$ server & $2$ server paralel \\
Waktu pelayanan & Eksponensial (mean $0{,}9$ menit) & Eksponensial (mean $1{,}8$ menit/server) \\
Intensitas trafik ($\rho$) & $0{,}90$ & $0{,}90$ \\
Disiplin antrean \& kondisi awal & FIFO; kosong dan server \textit{idle} & FIFO bersama; kosong dan kedua server \textit{idle} \\
Acuan teoritis Law (Ex. 10.1) & $d_Z(100) = 4{,}13$ menit & $d_K(100) = 3{,}70$ menit \\
\bottomrule
\end{tabular}
\end{table}

\subbab{4.2}{Pengembangan Model Zippytel ($M/M/1$)}
Model Zippytel disimpan sebagai \texttt{SOAL\_10\_2/MODEL/Soal\_10\_2\_Zippytel.cfg}. Aliran entitas mengikuti rantai \texttt{ArrivalGen} (\texttt{EntityGenerator}) $\to$ \texttt{WaitQueue} (\texttt{Queue} FIFO) $\to$ \texttt{Zippytel\_Server} (\texttt{Server} tunggal) $\to$ \texttt{Sink} (\texttt{EntitySink}). Distribusi kedatangan \texttt{ArrivalDist} (\texttt{Mean = 1.0 min}) mengatur \texttt{FirstArrivalTime} dan \texttt{InterArrivalTime}, sedangkan \texttt{ServiceDist} (\texttt{Mean = 0.9 min}) mengatur \texttt{ServiceTime}. Penetapan \texttt{MaxNumber = 100} bersama \texttt{RunDuration = 100000 min} memastikan tepat $100$ pelanggan memasuki antrean dan dilayani sampai selesai karena pada antrean FIFO pelanggan ke-101 tidak pernah memengaruhi delay $100$ pelanggan pertama. Output replikasi diekstrak langsung melalui \texttt{[WaitQueue].AverageQueueTime / 1[min]}.

\subbab{4.3}{Pengembangan Model Klunkytel ($M/M/2$)}
Model Klunkytel disimpan sebagai \texttt{SOAL\_10\_2/MODEL/Soal\_10\_2\_Klunkytel.cfg}. Untuk memodelkan dua server paralel yang berbagi satu antrean FIFO tunggal di JaamSim, digunakan pola \texttt{Resource}--\texttt{Seize}--\texttt{EntityDelay}--\texttt{Release}: \texttt{ArrivalGen} $\to$ \texttt{WaitQueue} $\to$ \texttt{Seize\_Server} (mengambil 1 unit dari \texttt{Klunkytel\_Servers} berkapasitas \texttt{Capacity = 2}) $\to$ \texttt{Service\_Delay} (\texttt{ServiceDist} eksponensial \texttt{Mean = 1.8 min}) $\to$ \texttt{Release\_Server} $\to$ \texttt{Sink}. Begitu salah satu dari dua server selesai melayani, pelanggan terdepan di \texttt{WaitQueue} langsung dilayani dan durasi tunggunya terekam akurat oleh \texttt{WaitQueue.AverageQueueTime}.

\subbab{4.4}{Implementasi dan Validasi di JaamSim}
Validasi awal dijalankan menggunakan berkas pratinjau satu replikasi (\texttt{Preview\_1Rep\_Zippytel.cfg} dan \texttt{Preview\_1Rep\_Klunkytel.cfg}) dengan \texttt{PrintReport = TRUE}. Pemeriksaan laporan resmi \texttt{.rep} dan \texttt{.dat} mengonfirmasi bahwa tepat $100$ pelanggan dihasilkan, tepat $100$ pelanggan keluar di \texttt{Sink}, \texttt{WaitQueue.NumberProcessed = 100.0}, dan nilai \texttt{AverageQueueTime} valid tanpa \texttt{NaN}.

\begin{table}[H]
\centering
\small
\caption{Hasil uji validasi 1-replikasi JaamSim 2026-05 untuk model Soal 10.2 (0 \texttt{NaN}).}
\begin{tabular}{llccc}
\toprule
\textbf{Model Validasi} & \textbf{Berkas Bukti (\texttt{.rep})} & \textbf{NumberProcessed} & \textbf{AverageQueueTime} & \textbf{Status} \\
\midrule
Zippytel ($M/M/1$) & \texttt{Zippytel\_Validation\_1Rep.rep} & """ + str(val["zippytel_n"]) + r""" & """ + f_id(val["zippytel_delay_min"], 4) + r""" menit & VALID (0 \texttt{NaN}) \\
Klunkytel ($M/M/2$) & \texttt{Klunkytel\_Validation\_1Rep.rep} & """ + str(val["klunkytel_n"]) + r""" & """ + f_id(val["klunkytel_delay_min"], 4) + r""" menit & VALID (0 \texttt{NaN}) \\
\bottomrule
\end{tabular}
\end{table}

Seluruh eksperimen Bagian~(a), (b), dan (c) dijalankan menggunakan pasangan \texttt{RandomSeed} dan \textit{offset} \texttt{GlobalSubstreamSeed} saling lepas agar data antar-eksperimen dan antar-tahap sepenuhnya independen, dengan seluruh keluaran \texttt{.dat} tersimpan rapi di \texttt{SOAL\_10\_2/OUTPUT/}.

\subbab{4.5}{Eksperimen Bagian (a): Paired-$t$ 90\% Confidence Interval}
Dijalankan $n_1 = 5$ replikasi independen Zippytel (\textit{seed} 101/102, \textit{offset} $+100$) dan $n_2 = 5$ replikasi independen Klunkytel (\textit{seed} 201/202, \textit{offset} $+200$). Secara metodologis dicatat eksplisit bahwa pasangan $Z_j = X_{1j} - X_{2j}$ dibentuk berdasarkan indeks replikasi $j = 1, \dots, 5$ sesuai instruksi soal \textit{paired-$t$} tanpa menggunakan \textit{Common Random Numbers} (CRN). Dengan $df = 4$ dan $t_{4,\,0{,}95} = 2{,}131847$, diperoleh hasil pada Tabel~\ref{tab:res102a}.

\begin{table}[H]
\centering
\small
\caption{Data $5$ replikasi independen JaamSim dan hasil Paired-$t$ 90\% CI Soal 10.2(a).}
\label{tab:res102a}
\begin{tabular}{cccc}
\toprule
\textbf{Replikasi ($j$)} & \textbf{$X_{1j}$ Zippytel (menit)} & \textbf{$X_{2j}$ Klunkytel (menit)} & \textbf{$Z_j = X_{1j} - X_{2j}$ (menit)} \\
\midrule
""" + rows_10_2a + r"""
\midrule
\multicolumn{3}{l}{Rata-rata selisih $\bar{Z}(5)$} & """ + f_id(pa["Z_bar"], 6) + r""" \\
\multicolumn{3}{l}{Variansi sampel $S_Z^2(5)$ \;|\; Standar deviasi $S_Z(5)$} & """ + f_id(pa["S2_Z"], 6) + r""" \;|\; """ + f_id(pa["S_Z"], 6) + r""" \\
\multicolumn{3}{l}{Nilai kritis $t_{4,\,0{,}95}$ \;|\; Standard Error ($\text{SE}$) \;|\; Half-width ($\text{HW}$)} & """ + f_id(pa["t_crit"], 6) + r""" \;|\; """ + f_id(pa["SE"], 4) + r""" \;|\; """ + f_id(pa["half_width"], 4) + r""" \\
\multicolumn{3}{l}{\textbf{\color{DarkGreen}Interval Kepercayaan 90\% untuk $\zeta$}} & \textbf{\color{DarkGreen}$[""" + f_id(pa["CI_lower"], 6) + r""";\; """ + f_id(pa["CI_upper"], 6) + r"""]$} \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{figures/xl_paired_t.png}
\caption{Perhitungan formula aktif Paired-$t$ 90\% CI pada \texttt{Analysis\_Paired\_t.xlsx}.}
\end{figure}

Interval kepercayaan $90\%$ yang diperoleh adalah $[-1{,}2717;\; 4{,}4207]$ menit. Karena interval memuat $0$, belum terdapat bukti statistik signifikan pada tingkat kepercayaan $90\%$ untuk membedakan kedua sistem. Meskipun nilai teoritis $\zeta = 0{,}43$ menit tercakup di dalam interval, lebar interval sebesar $5{,}69$ menit memperlihatkan bahwa $5$ replikasi masih terlalu kecil untuk sistem berutilisasi $90\%$.

\subbab{4.6}{Eksperimen Bagian (b): Welch-$t$ 90\% Confidence Interval}
Dijalankan sampel independen baru terpisah dari Bagian~(a), yaitu $n_1 = 5$ replikasi Zippytel (\textit{seed} 111/112, \textit{offset} $+300$) dan $n_2 = 10$ replikasi Klunkytel (\textit{seed} 211/212, \textit{offset} $+400$). Karena $n_1 \neq n_2$ dan variansi tidak diasumsikan sama, digunakan pendekatan Welch-$t$ dengan pembulatan $\hat{f}$ ke bilangan bulat terdekat sesuai Law \textit{Section 10.2.2}.

\begin{table}[H]
\centering
\small
\caption{Data replikasi independen ($n_1=5, n_2=10$) dan hasil Welch-$t$ 90\% CI Soal 10.2(b).}
\begin{tabular}{ccc}
\toprule
\textbf{Replikasi ($j$)} & \textbf{Zippytel $X_{1j}$ ($n_1=5$, menit)} & \textbf{Klunkytel $X_{2j}$ ($n_2=10$, menit)} \\
\midrule
""" + rows_10_2b + r"""
\midrule
Rata-rata $\bar{X}_i$ & """ + f_id(pb["X1_bar"], 6) + r""" & """ + f_id(pb["X2_bar"], 6) + r""" \\
Variansi $S_i^2$ \;|\; Std. Deviasi $S_i$ & """ + f_id(pb["S2_1"], 4) + r""" \;|\; """ + f_id(pb["S_1"], 4) + r""" & """ + f_id(pb["S2_2"], 4) + r""" \;|\; """ + f_id(pb["S_2"], 4) + r""" \\
Selisih $\bar{X}_1 - \bar{X}_2$ & \multicolumn{2}{c}{""" + f_id(pb["diff"], 6) + r""" menit} \\
$\hat{f}$ (eksak) $\to df$ bulat \;|\; $t_{9,\,0{,}95}$ & \multicolumn{2}{c}{""" + f_id(pb["f_hat_exact"], 4) + r""" $\to df = """ + str(pb["df"]) + r"""$ \;|\; $t = """ + f_id(pb["t_crit"], 6) + r"""$} \\
Standard Error ($\text{SE}$) \;|\; Half-width ($\text{HW}$) & \multicolumn{2}{c}{""" + f_id(pb["SE"], 4) + r""" menit \;|\; """ + f_id(pb["half_width"], 4) + r""" menit} \\
\textbf{\color{DarkGreen}Interval Kepercayaan 90\% untuk $\zeta$} & \multicolumn{2}{c}{\textbf{\color{DarkGreen}$[""" + f_id(pb["CI_lower"], 6) + r""";\; """ + f_id(pb["CI_upper"], 6) + r"""]$ menit}} \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{figures/xl_welch_t.png}
\caption{Perhitungan formula aktif Welch-$t$ 90\% CI pada \texttt{Analysis\_Welch\_t.xlsx}.}
\end{figure}

Diperoleh $\hat{f} = 9{,}1399 \approx 9$, $t_{9,\,0{,}95} = 1{,}833113$, dan $\text{CI}_{90\%} = [-3{,}3465;\; 2{,}6142]$ menit. Interval ini kembali memuat $0$ (serta mencakup $\zeta = 0{,}43$ menit), bahkan estimasi titiknya berbalik negatif ($-0{,}3662$ menit) akibat munculnya dua replikasi Klunkytel berdelay tinggi ($9{,}39$ dan $10{,}82$ menit). Hal ini menegaskan tingginya ketidakpastian inferensi pada ukuran sampel kecil.

\subbab{4.7}{Eksperimen Bagian (c): Prosedur Dudewicz--Dalal ($\mathcal{DD}$)}
Prosedur $\mathcal{DD}$ diterapkan untuk $k = 2$, $n_0 = 20$, $P^* = 0{,}90$, $d^* = 0{,}40$ menit, dan konstanta kritis $h_1 = 1{,}896$ (Tabel 10.4 / Tabel 10.11 Appendix 10B Law). Dari $20$ replikasi pilot Tahap~1 diperoleh $S_1^2 = 5{,}8888$ sehingga Zippytel membutuhkan $N_1 = \max\{21, \lceil 1{,}896^2 \cdot 5{,}8888 / 0{,}4^2 \rceil\} = 133$ replikasi ($+113$ tambahan), sedangkan Klunkytel dengan $S_2^2 = 2{,}8663$ membutuhkan $N_2 = 65$ replikasi ($+45$ tambahan). Setelah menjalankan replikasi tambahan Tahap~2 pada \textit{seed offset} terpisah ($+5000$ dan $+6000$), bobot dan \textit{weighted sample mean} disajikan pada Tabel~\ref{tab:res102c}.

\begin{table}[H]
\centering
\small
\setlength{\tabcolsep}{4.5pt}
\caption{Hasil Prosedur Dudewicz--Dalal ($\mathcal{DD}$) JaamSim untuk Soal 10.2(c) ($h_1 = 1{,}896$, $d^* = 0{,}40$ menit).}
\label{tab:res102c}
\begin{tabular}{lcccccccc}
\toprule
\textbf{Sistem} & $\bar{X}_i^{(1)}$ & $S_i^2(20)$ & $N_i$ & $+N_{\text{add}}$ & $\bar{X}_i^{(2)}$ & $W_{i1}$ & $W_{i2}$ & $\tilde{X}_i$ (mnt) \\
\midrule
Zippytel ($M/M/1$) & """ + f_id(z_dd["X_bar_1"], 4) + r""" & """ + f_id(z_dd["S2_1"], 4) + r""" & """ + str(z_dd["N_i"]) + r""" & """ + str(z_dd["N_add"]) + r""" & """ + f_id(z_dd["X_bar_2"], 4) + r""" & """ + f_id(z_dd["W_i1"], 4) + r""" & """ + f_id(z_dd["W_i2"], 4) + r""" & """ + f_id(z_dd["X_tilde"], 4) + r""" \\
\textbf{\color{DarkGreen}Klunkytel ($M/M/2$)} & \textbf{\color{DarkGreen}""" + f_id(k_dd["X_bar_1"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(k_dd["S2_1"], 4) + r"""} & \textbf{\color{DarkGreen}""" + str(k_dd["N_i"]) + r"""} & \textbf{\color{DarkGreen}""" + str(k_dd["N_add"]) + r"""} & \textbf{\color{DarkGreen}""" + f_id(k_dd["X_bar_2"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(k_dd["W_i1"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(k_dd["W_i2"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(k_dd["X_tilde"], 4) + r"""} \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.98\textwidth]{figures/xl_dd_10_2.png}
\caption{Perhitungan aktif Prosedur $\mathcal{DD}$ Soal 10.2(c) dan validasi acuan Law pada \texttt{Analysis\_DD\_10\_2.xlsx}.}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{figures/grafik_soal_10_2.png}
\caption{Visualisasi Soal 10.2: CI 90\% Paired-$t$ \& Welch-$t$ (kiri) serta perbandingan Prosedur $\mathcal{DD}$ terhadap nilai acuan Law \textit{Example 10.1} (kanan).}
\end{figure}

\subbab{4.8}{Interpretasi dan Kesimpulan Soal 10.2}
\kesimpulanbox{Kesimpulan dan Catatan Kritis Indifference Zone --- Soal 10.2}{
Berdasarkan kriteria minimisasi waktu tunggu pada Prosedur $\mathcal{DD}$, sistem terpilih adalah \textbf{Klunkytel ($M/M/2$)} dengan \textit{weighted sample mean} $\tilde{X}_2(65) = \mathbf{""" + f_id(k_dd["X_tilde"], 4) + r"""\text{ menit}}$ dibandingkan Zippytel $\tilde{X}_1(133) = """ + f_id(z_dd["X_tilde"], 4) + r"""\text{ menit}$. Kedua estimasi ini sangat dekat dengan nilai acuan \textit{Example 10.1} Law ($3{,}70$ dan $4{,}13$ menit). Namun, selisih yang teramati sebesar $\mathbf{""" + f_id(diff_dd2, 4) + r"""\text{ menit}}$ masih lebih kecil daripada parameter \textit{indifference zone} $d^* = 0{,}40\text{ menit}$. Oleh karena itu, keunggulan Klunkytel harus ditafsirkan secara hati-hati sebagai indikasi performa moderat yang berada di dalam zona indiferensi tanpa mengklaim bahwa selisih sampel telah melampaui batas $d^*$.
}

% ==============================================================================
% BAB V — IMPLEMENTASI DAN ANALISIS SOAL 10.4
% ==============================================================================
\bab{BAB V}{IMPLEMENTASI DAN ANALISIS SOAL 10.4}

\subbab{5.1}{Deskripsi Sistem Job-Shop dan Business Process Manufaktur}
Dari sudut pandang \textbf{\textit{Business Process} industri manufaktur (\textit{job-shop manufacturing})}, Soal 10.4 (Averill M. Law \textit{Section 2.7}, hlm. 604) memodelkan lantai produksi berbasis pesanan (\textit{make-to-order}) yang terdiri atas lima stasiun kerja fungsional (WS1--WS5) berkapasitas mesin awal $[3, 2, 4, 3, 1]$. Alur proses bisnis berlangsung secara \textit{end-to-end} melalui lima tahapan operasional:
\begin{enumerate}
    \item \textbf{Penerimaan Order (\textit{Order Arrival}):} pesanan kerja (\textit{job}) masuk ke lantai produksi secara acak mengikuti proses Poisson dengan rata-rata $4$ \textit{job}/jam.
    \item \textbf{Klasifikasi Produk dan Routing:} setiap \textit{job} diklasifikasikan ke dalam Tipe 1 ($30\%$, $4$ tahap operasi), Tipe 2 ($50\%$, $3$ tahap operasi), atau Tipe 3 ($20\%$, $5$ tahap operasi) sesuai spesifikasi teknik produknya.
    \item \textbf{Antrean Stasiun Kerja (\textit{FIFO Queueing}):} \textit{job} berpindah ke stasiun sesuai urutan rute dan mengantre secara FIFO pada antrean bersama apabila seluruh mesin di stasiun tersebut sedang sibuk.
    \item \textbf{Pemrosesan Multi-Tahap:} \textit{job} mengambil $1$ unit mesin, menjalani proses pemesinan berdistribusi 2-Erlang, melepaskan mesin, lalu kembali ke pengendali rute menuju stasiun berikutnya.
    \item \textbf{Penyelesaian Produk Jadi (\textit{Job Completion}):} \textit{job} keluar dari lantai produksi setelah operasi terakhir selesai dan total waktu tunggu antreannya dicatat menurut tipe produk.
\end{enumerate}

Dalam operasi manufaktur, akumulasi waktu tunggu antrean (\textit{job total delay}) berbanding lurus dengan panjangnya \textit{manufacturing lead time}, penumpukan persediaan setengah jadi (\textit{Work-In-Process} / WIP), dan risiko keterlambatan pengiriman. Pada \textit{Section 2.7.3} (Fig. 2.46), evaluasi satu replikasi sistem eksisting menunjukkan WS1, WS2, dan WS4 sebagai tiga stasiun terpadat. Manajemen memiliki anggaran untuk menambah tepat $1$ mesin baru pada salah satu dari ketiga stasiun tersebut, sehingga Prosedur $\mathcal{DD}$ ($n_0 = 20$, $P^* = 0{,}90$, $d^* = 1$ jam) diterapkan guna menentukan rekomendasi terbaik secara statistik.

\subbab{5.2}{Parameter Kedatangan dan Jenis Job}
Waktu antar-kedatangan \textit{job} mengikuti distribusi eksponensial berata-rata $E(A) = 0{,}25$ jam ($\lambda = 4$ \textit{job}/jam). Distribusi probabilitas tipe \textit{job} adalah $p_1 = 0{,}30$ (Tipe 1), $p_2 = 0{,}50$ (Tipe 2), dan $p_3 = 0{,}20$ (Tipe 3), dengan jumlah probabilitas tepat $1{,}00$.

\begin{table}[H]
\centering
\small
\caption{Kapasitas mesin awal, kedatangan, bauran produk, dan rute \textit{job} (Law \textit{Section 2.7}).}
\begin{tabular}{ccccl}
\toprule
\textbf{WS} & \textbf{Mesin Awal} & \textbf{Tipe Job} & \textbf{Prob.} & \textbf{Rute Stasiun Kerja} \\
\midrule
WS1 & 3 & Tipe 1 & 0,30 & WS3 $\to$ WS1 $\to$ WS2 $\to$ WS5 \\
WS2 & 2 & Tipe 2 & 0,50 & WS4 $\to$ WS1 $\to$ WS3 \\
WS3 & 4 & Tipe 3 & 0,20 & WS2 $\to$ WS5 $\to$ WS1 $\to$ WS4 $\to$ WS3 \\
WS4 & 3 & Kedatangan & Exp($0{,}25$ h) & Rata-rata $\lambda = 4$ \textit{job}/jam \\
WS5 & 1 & Antrean & FIFO & $1$ \texttt{Resource} bersama per stasiun \\
\bottomrule
\end{tabular}
\end{table}

\subbab{5.3}{Routing, Waktu Pelayanan, dan Analisis Beban Kerja Teoritis}
Seluruh $12$ operasi pemesinan berdistribusi 2-Erlang (\texttt{GammaDistribution}, \texttt{Shape = 2}). Dari probabilitas tiap tipe \textit{job} dan mean layanan per operasi, intensitas trafik teoritis $\rho_k = \lambda W_k / m_k$ pada konfigurasi \textit{baseline} $[3, 2, 4, 3, 1]$ dihitung secara analitis pada Tabel~\ref{tab:load104}.

\begin{table}[H]
\centering
\small
\setlength{\tabcolsep}{4.5pt}
\caption{Mean waktu layanan 2-Erlang ($12$ operasi) dan intensitas trafik teoritis konfigurasi \textit{baseline}.}
\label{tab:load104}
\begin{tabular}{clcccc}
\toprule
\textbf{Tipe} & \textbf{Mean Layanan 2-Erlang per Rute (jam)} & \textbf{WS} & \textbf{Beban $W_k$} & \textbf{$m_k$} & \textbf{$\rho_k$ Teoritis} \\
\midrule
1 & WS3 ($0{,}50$) $\to$ WS1 ($0{,}60$) $\to$ WS2 ($0{,}85$) $\to$ WS5 ($0{,}50$) & WS1 & 0,720 & 3 & 96,0\% \\
2 & WS4 ($1{,}10$) $\to$ WS1 ($0{,}80$) $\to$ WS3 ($0{,}75$) & \textbf{\color{DarkGreen}WS2} & \textbf{\color{DarkGreen}0,495} & \textbf{\color{DarkGreen}2} & \textbf{\color{DarkGreen}99,0\%} \\
3 & WS2 ($1{,}20$) $\to$ WS5 ($0{,}25$) $\to$ WS1 ($0{,}70$) $\to$ WS4 ($0{,}90$) $\to$ WS3 ($1{,}00$) & WS3 & 0,725 & 4 & 72,5\% \\
--- & Seluruh operasi dimodelkan \texttt{GammaDistribution} (\texttt{Shape=2}) & WS4 & 0,730 & 3 & 97,3\% \\
--- & Laju kedatangan $\lambda = 4$ \textit{job}/jam & WS5 & 0,200 & 1 & 80,0\% \\
\bottomrule
\end{tabular}
\end{table}

Analisis teoritis ini menunjukkan temuan kunci: walaupun WS1 ($96{,}0\%$), WS2 ($99{,}0\%$), dan WS4 ($97{,}3\%$) seluruhnya berutilisasi tinggi, \textbf{WS2 berada paling dekat dengan ambang ketidakstabilan ($99{,}0\%$)}, sehingga antrean di WS2 berpotensi menimbulkan lonjakan delay dan variansi paling ekstrem di dalam sistem.

\subbab{5.4}{Pengembangan Model Baseline di JaamSim}
Model \textit{baseline} (\texttt{SOAL\_10\_4/MODEL/Baseline.cfg}) memakai arsitektur \textit{router} terpusat. Setiap entitas \texttt{Job} memiliki empat atribut pada \texttt{AttributeDefinitionList}: \texttt{JobType}, \texttt{Step}, \texttt{EnterQ}, dan \texttt{TotalDelay}. Entitas dibangkitkan oleh \texttt{JobGen}, diklasifikasikan oleh \texttt{SetJobType}, lalu dialirkan ke blok \texttt{Branch} bernama \texttt{Router}. Pada tiap stasiun $k \in \{1,\dots,5\}$, entitas melewati \texttt{Enter\_WSk} (mencatat \texttt{EnterQ = SimTime}) $\to$ \texttt{Q\_WSk} (FIFO) $\to$ \texttt{Seize\_WSk} (\texttt{ResWSk}) $\to$ \texttt{Start\_WSk} (menambah delay ke \texttt{TotalDelay} dan menaikkan \texttt{Step}) $\to$ \texttt{Srv\_WSk} (2-Erlang sesuai \texttt{JobType}) $\to$ \texttt{Rel\_WSk} (melepas \texttt{ResWSk} dan kembali ke \texttt{Router}). Penggunaan satu \texttt{Resource} bersama per stasiun memastikan seluruh tipe \textit{job} memperebutkan kapasitas mesin yang sama secara realistis.

\subbab{5.5}{Perhitungan Overall Average Job Total Delay}
Setelah operasi terakhir rampung, \texttt{Router} mengalirkan entitas ke \texttt{ExitBranch} yang memilah \textit{job} berdasarkan \texttt{JobType} ke tiga objek \texttt{Statistics} (\texttt{StatType1}, \texttt{StatType2}, \texttt{StatType3}, bertipe \texttt{TimeUnit}, \texttt{SampleValue = this.obj.TotalDelay}). Nilai \texttt{TotalDelay} murni merupakan akumulasi waktu tunggu antrean tanpa waktu pelayanan. Ukuran performa per replikasi dihitung oleh JaamSim melalui pembobotan probabilitas tipe \textit{job} sesuai Law \textit{Section 2.7}:
\begin{equation}
    X_{ij} = 0{,}30\,\bar{D}_1 + 0{,}50\,\bar{D}_2 + 0{,}20\,\bar{D}_3.
\end{equation}

\subbab{5.6}{Pengaturan Warm-up dan Periode Pengamatan}
Untuk meniadakan bias inisialisasi lantai produksi kosong sesuai Prob.~2.7 buku Law, periode \textit{warm-up} ditetapkan sebesar $10$ hari kerja ($10 \times 8 = 80$ jam) melalui \texttt{Simulation InitializationDuration \{ 80 h \}}, diikuti periode pengamatan $90$ hari kerja ($90 \times 8 = 720$ jam) melalui \texttt{Simulation RunDuration \{ 720 h \}}. Pada jam simulasi ke-80, JaamSim secara otomatis mereset seluruh statistik \texttt{StatType1..3} dan \texttt{ResWS1..5} sambil mempertahankan seluruh \textit{job} yang sedang berada dalam antrean maupun mesin, sehingga total durasi per replikasi adalah $800$ jam.

\subbab{5.7}{Validasi Baseline}
Uji validasi 1-replikasi (\texttt{Baseline\_Validation\_1Rep.rep}) mengonfirmasi ketiga tipe \textit{job} menyelesaikan rute tanpa \textit{deadlock}, \texttt{TotalTime = 720.0 h}, dan keluaran non-\texttt{NaN} ($""" + f_id(val["jobshop_baseline_delay_h"], 4) + r"""$ jam). Selanjutnya dijalankan $20$ replikasi independen \textit{baseline} (\texttt{Baseline\_20Rep.dat}) yang menghasilkan rata-rata \textit{overall average job total delay} sebesar $\mathbf{""" + f_id(base["mean"], 4) + r"""\text{ jam}}$ ($S = """ + f_id(base["sd"], 4) + r"""$ jam, $S^2 = """ + f_id(base["var"], 4) + r"""$) dengan profil utilisasi sangat cocok terhadap nilai teoritis (Tabel~\ref{tab:valbase}).

\begin{table}[H]
\centering
\small
\caption{Validasi utilisasi model \textit{Baseline} $[3, 2, 4, 3, 1]$ ($20$ replikasi JaamSim) vs. beban teoritis.}
\label{tab:valbase}
\begin{tabular}{cccccc}
\toprule
\textbf{Workstation} & \textbf{Kapasitas} & \textbf{Utilisasi Teoritis} & \textbf{Simulasi (20 Rep)} & \textbf{Selisih Abs.} & \textbf{Status} \\
\midrule
WS1 & 3 & 96,0\% & """ + f_id(base["mean_utils"][0]*100, 1) + r"""\% & """ + f_id(abs(96.0 - base["mean_utils"][0]*100), 1) + r"""\% & \textit{Bottleneck} \\
\textbf{\color{DarkGreen}WS2} & \textbf{\color{DarkGreen}2} & \textbf{\color{DarkGreen}99,0\%} & \textbf{\color{DarkGreen}""" + f_id(base["mean_utils"][1]*100, 1) + r"""\%} & \textbf{\color{DarkGreen}""" + f_id(abs(99.0 - base["mean_utils"][1]*100), 1) + r"""\%} & \textbf{\color{DarkGreen}\textit{Bottleneck} Terberat} \\
WS3 & 4 & 72,5\% & """ + f_id(base["mean_utils"][2]*100, 1) + r"""\% & """ + f_id(abs(72.5 - base["mean_utils"][2]*100), 1) + r"""\% & Longgar \\
WS4 & 3 & 97,3\% & """ + f_id(base["mean_utils"][3]*100, 1) + r"""\% & """ + f_id(abs(97.3 - base["mean_utils"][3]*100), 1) + r"""\% & \textit{Bottleneck} \\
WS5 & 1 & 80,0\% & """ + f_id(base["mean_utils"][4]*100, 1) + r"""\% & """ + f_id(abs(80.0 - base["mean_utils"][4]*100), 1) + r"""\% & Moderat \\
\bottomrule
\end{tabular}
\end{table}

\subbab{5.8}{Pengembangan Alternatif WS1, WS2, dan WS4}
Dari model \textit{baseline} tervalidasi, disalin tiga konfigurasi alternatif di \texttt{SOAL\_10\_4/MODEL/} yang hanya mengubah kapasitas satu stasiun: \texttt{AltA\_WS1.cfg} ($[4, 2, 4, 3, 1]$, menurunkan $\rho_1$ teoritis ke $72{,}0\%$), \texttt{AltB\_WS2.cfg} ($[3, 3, 4, 3, 1]$, menurunkan $\rho_2$ teoritis ke $66{,}0\%$), dan \texttt{AltC\_WS4.cfg} ($[3, 2, 4, 4, 1]$, menurunkan $\rho_4$ teoritis ke $73{,}0\%$). Seluruh parameter lain dipertahankan identik, sedangkan \texttt{RandomSeed} dan \textit{offset} \texttt{GlobalSubstreamSeed} dibedakan untuk menjamin independensi penuh.

\subbab{5.9}{Prosedur $\mathcal{DD}$ untuk Tiga Alternatif}
Prosedur $\mathcal{DD}$ dijalankan dengan $k = 3$, $n_0 = 20$, $P^* = 0{,}90$, $d^* = 1{,}0$ jam, dan $h_1 = 2{,}342$. Pada Tahap~1 ($20$ replikasi pilot), perbedaan variansi sangat mencolok: Alt~A ($S_1^2 = 33{,}7982 \implies N_1 = 186$) dan Alt~C ($S_3^2 = 20{,}0123 \implies N_3 = 110$) tetap bervariansi besar karena WS2 masih berada pada utilisasi kritis $\sim 97\%$, sedangkan Alt~B (+WS2) meredam variansi secara drastis menjadi $S_2^2 = 4{,}0151$ sehingga hanya membutuhkan $N_2 = 23$ replikasi ($+3$ tambahan).

\begin{table}[H]
\centering
\small
\setlength{\tabcolsep}{4pt}
\caption{Hasil Prosedur Dudewicz--Dalal ($\mathcal{DD}$) JaamSim untuk Soal 10.4 ($h_1 = 2{,}342$, $d^* = 1{,}0$ jam).}
\begin{tabular}{lcccccccc}
\toprule
\textbf{Alternatif (Mesin)} & $\bar{X}_i^{(1)}$ & $S_i^2(20)$ & $N_i$ & $+N_{\text{add}}$ & $\bar{X}_i^{(2)}$ & $W_{i1}$ & $W_{i2}$ & $\tilde{X}_i$ (jam) \\
\midrule
Alt A: +WS1 $[4,2,4,3,1]$ & """ + f_id(a_dd["X_bar_1"], 4) + r""" & """ + f_id(a_dd["S2_1"], 4) + r""" & """ + str(a_dd["N_i"]) + r""" & """ + str(a_dd["N_add"]) + r""" & """ + f_id(a_dd["X_bar_2"], 4) + r""" & """ + f_id(a_dd["W_i1"], 4) + r""" & """ + f_id(a_dd["W_i2"], 4) + r""" & """ + f_id(a_dd["X_tilde"], 4) + r""" \\
\textbf{\color{DarkGreen}Alt B: +WS2 $[3,3,4,3,1]$} & \textbf{\color{DarkGreen}""" + f_id(b_dd["X_bar_1"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(b_dd["S2_1"], 4) + r"""} & \textbf{\color{DarkGreen}""" + str(b_dd["N_i"]) + r"""} & \textbf{\color{DarkGreen}""" + str(b_dd["N_add"]) + r"""} & \textbf{\color{DarkGreen}""" + f_id(b_dd["X_bar_2"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(b_dd["W_i1"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(b_dd["W_i2"], 4) + r"""} & \textbf{\color{DarkGreen}""" + f_id(b_dd["X_tilde"], 4) + r"""} \\
Alt C: +WS4 $[3,2,4,4,1]$ & """ + f_id(c_dd["X_bar_1"], 4) + r""" & """ + f_id(c_dd["S2_1"], 4) + r""" & """ + str(c_dd["N_i"]) + r""" & """ + str(c_dd["N_add"]) + r""" & """ + f_id(c_dd["X_bar_2"], 4) + r""" & """ + f_id(c_dd["W_i1"], 4) + r""" & """ + f_id(c_dd["W_i2"], 4) + r""" & """ + f_id(c_dd["X_tilde"], 4) + r""" \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.98\textwidth]{figures/xl_dd_10_4.png}
\caption{Perhitungan aktif Prosedur $\mathcal{DD}$ Soal 10.4, validasi \textit{baseline}, dan perbandingan Law \textit{Section 2.7.3} pada \texttt{Analysis\_DD\_10\_4.xlsx}.}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.98\textwidth]{figures/xl_dd_10_4_formulas.png}
\caption{Bukti audit mode \textit{Show Formulas} pada \texttt{Analysis\_DD\_10\_4.xlsx} (0 galat formula).}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{figures/jaamsim_cmd_asli.jpg}
\caption{Tangkapan layar Command Prompt eksekusi langsung \texttt{JaamSim2026-05.exe} untuk seluruh eksperimen Soal 10.2 dan Soal 10.4 (0 \texttt{NaN}).}
\end{figure}

\subbab{5.10}{Perbandingan dengan Section 2.7.3}
Tabel~\ref{tab:cmp273} memperlihatkan perbandingan langsung antara hasil satu replikasi pada akhir \textit{Section 2.7.3} buku Law dengan hasil Prosedur $\mathcal{DD}$ multi-replikasi dari JaamSim.

\begin{table}[H]
\centering
\small
\setlength{\tabcolsep}{4.5pt}
\caption{Perbandingan hasil satu replikasi Law \textit{Section 2.7.3} vs. Prosedur $\mathcal{DD}$ (JaamSim 2026-05).}
\label{tab:cmp273}
\begin{tabular}{lcccc}
\toprule
\textbf{Konfigurasi} & \textbf{Law 2.7.3 (1 Rep)} & \textbf{JaamSim $\mathcal{DD}$ (jam)} & \textbf{Penurunan vs. Base} & \textbf{Peringkat $\mathcal{DD}$} \\
\midrule
Eksisting $[3,2,4,3,1]$ & 10,9 jam & """ + f_id(base["mean"], 4) + r""" (20 rep) & 0,00 jam & Baseline \\
Alt A: +WS1 $[4,2,4,3,1]$ & 8,1 jam & """ + f_id(a_dd["X_tilde"], 4) + r""" ($N=186$) & """ + f_id(drop_a, 2) + r""" jam (17,0\%) & 3 \\
\textbf{\color{DarkGreen}Alt B: +WS2 $[3,3,4,3,1]$} & 7,6 jam & \textbf{\color{DarkGreen}""" + f_id(b_dd["X_tilde"], 4) + r""" ($N=23$)} & \textbf{\color{DarkGreen}""" + f_id(drop_b, 2) + r""" jam (35,6\%)} & \textbf{\color{DarkGreen}1 (Terbaik)} \\
Alt C: +WS4 $[3,2,4,4,1]$ & \textbf{7,5 jam} (1 rep) & """ + f_id(c_dd["X_tilde"], 4) + r""" ($N=110$) & """ + f_id(drop_c, 2) + r""" jam (25,2\%) & 2 \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{figures/grafik_soal_10_4.png}
\caption{Perbandingan \textit{overall average job total delay} Prosedur $\mathcal{DD}$ JaamSim terhadap satu replikasi Law \textit{Section 2.7.3} (kiri) serta profil utilisasi $5$ stasiun kerja (kanan).}
\end{figure}

Pada akhir \textit{Section 2.7.3}, satu replikasi per konfigurasi sempat memenangkan WS4 ($7{,}5$ jam) secara tipis sebesar $0{,}1$ jam atas WS2 ($7{,}6$ jam), yang oleh Law sendiri disebut masih tentatif. Melalui total $319$ replikasi independen pada Prosedur $\mathcal{DD}$ ($186 + 23 + 110$), peringkat tersebut berbalik secara meyakinkan: \textbf{Alt~B (+WS2)} unggul $1{,}30$ jam ($> d^* = 1{,}0$ jam) atas Alt~C (+WS4) dan $2{,}32$ jam atas Alt~A (+WS1).

\subbab{5.11}{Interpretasi dan Kesimpulan Soal 10.4}
\kesimpulanbox{Rekomendasi Final dan Peningkatan Studi (Moral Example 10.1) --- Soal 10.4}{
Prosedur $\mathcal{DD}$ merekomendasikan \textbf{Alternatif B: menambah $1$ mesin pada Stasiun Kerja 2 ($[3, 3, 4, 3, 1]$)} dengan \textit{weighted mean} terendah $\tilde{X}_2(23) = \mathbf{""" + f_id(b_dd["X_tilde"], 4) + r"""\text{ jam}}$ (turun $35{,}6\%$ dari \textit{baseline} $""" + f_id(base["mean"], 4) + r"""$ jam) dan variansi turun dari $16{,}57$ menjadi $4{,}02$. Karena keunggulan terhadap peringkat kedua ($""" + f_id(c_dd["X_tilde"] - b_dd["X_tilde"], 2) + r"""$ jam) melampaui $d^* = 1{,}0$ jam, jaminan probabilitas seleksi benar minimal $P^* = 0{,}90$ terpenuhi secara kuat. Mengacu pada \textbf{moral Example 10.1}, studi ini dapat ditingkatkan dengan: (1) memasukkan seluruh $k = 5$ stasiun kerja ke dalam Prosedur $\mathcal{DD}$ tanpa menyaring kandidat dari satu replikasi awal Fig.~2.46; (2) menerapkan \textit{Common Random Numbers} (CRN) pada prosedur seleksi berkorelasi seperti Nelson--Matejcik; (3) menguji sensitivitas $d^*$ lebih ketat; serta (4) memperluas evaluasi ke skenario multi-mesin dan analisis biaya investasi.
}

% ==============================================================================
% BAB VI — PEMBAHASAN HASIL DAN REKOMENDASI DECISION POLICY
% ==============================================================================
\bab{BAB VI}{PEMBAHASAN HASIL DAN REKOMENDASI DECISION POLICY}

\subbab{6.1}{Perbandingan dan Interpretasi Hasil Soal 10.2}
Ketiga eksperimen pada Soal 10.2 memperlihatkan evolusi presisi inferensi statistik terhadap ukuran sampel. Pada Bagian~(a) ($n_1=n_2=5$) dan Bagian~(b) ($n_1=5, n_2=10$), kedua interval kepercayaan $90\%$ ($[-1{,}27;\; 4{,}42]$ dan $[-3{,}35;\; 2{,}61]$ menit) masih lebar ($> 5{,}6$ menit) dan memuat $0$, bahkan tanda estimasi titik berbalik negatif pada Bagian~(b) akibat dua observasi ekor kanan Klunkytel. Sebaliknya, alokasi adaptif Prosedur $\mathcal{DD}$ ($N_1=133$, $N_2=65$) langsung menstabilkan estimasi hingga sangat mendekati nilai teoritis Law ($3{,}9732$ vs. $4{,}13$ menit untuk Zippytel; $3{,}7411$ vs. $3{,}70$ menit untuk Klunkytel). Kendati demikian, selisih $0{,}2321$ menit masih lebih kecil dari $d^* = 0{,}40$ menit sehingga secara praktis kedua sistem masih berada di dalam \textit{indifference zone}.

\subbab{6.2}{Perbandingan dan Interpretasi Hasil Soal 10.4}
Pada Soal 10.4, mekanisme adaptif Prosedur $\mathcal{DD}$ sangat menonjol: penambahan mesin pada WS1 maupun WS4 tetap membiarkan WS2 beroperasi di ambang ketidakstabilan ($\sim 97\%$; teoritis $99{,}0\%$), sehingga variansi delay tetap tinggi ($S_1^2 = 33{,}80$ dan $S_3^2 = 20{,}01$) dan membutuhkan $186$ serta $110$ replikasi. Sebaliknya, penambahan $1$ mesin pada WS2 (Alt~B) langsung menurunkan utilisasi WS2 ke $\sim 66\%$, memangkas rata-rata total delay $35{,}6\%$ sekaligus menurunkan variansi sebesar $75{,}8\%$ ($S_2^2 = 4{,}02$, cukup $N_2 = 23$ replikasi). Pembalikan peringkat terhadap satu replikasi \textit{Section 2.7.3} membuktikan secara nyata bahaya pengambilan keputusan investasi pabrik dari satu replikasi tunggal.

\subbab{6.3}{Rekomendasi Decision Policy dan Alternatif Kebijakan}
Berdasarkan seluruh temuan \textit{Output Analysis}, dirumuskan \textbf{Rekomendasi \textit{Decision Policy}} yang lebih unggul dibandingkan pendekatan heuristik satu replikasi, lengkap dengan evaluasi alternatif kebijakan bagi manajemen:

\textbf{1. Kebijakan Arsitektur Layanan (Soal 10.2):} Manajemen direkomendasikan menerapkan kebijakan \textbf{multi-server paralel dengan antrean FIFO bersama (Klunkytel, $M/M/2$)} apabila target utama adalah menekan rata-rata waktu tunggu ($3{,}7411$ vs. $3{,}9732$ menit) sekaligus memitigasi risiko \textit{single point of failure} (bila $1$ server terganggu, server kedua tetap beroperasi). Namun karena selisih $0{,}2321$ menit berada di dalam \textit{indifference zone} $d^* = 0{,}40$ menit, \textbf{alternatif kebijakan berbasis biaya} layak dipakai: apabila biaya pengadaan dan pemeliharaan $2$ server Klunkytel jauh lebih mahal daripada $1$ server cepat Zippytel, pemilihan Zippytel dapat dibenarkan secara ekonomis karena dampak waktu tunggunya tidak melampaui ambang praktis $0{,}40$ menit.

\textbf{2. Kebijakan Ekspansi Kapasitas dan Operasional Manufaktur (Soal 10.4):} Rekomendasi \textit{decision policy} utama adalah \textbf{Kebijakan Ekspansi Berbasis \textit{Bottleneck} Terberat dan Seleksi Statistik $\mathcal{DD}$}, yakni menambah $1$ mesin pada \textbf{WS2 ($[3, 3, 4, 3, 1]$)}. Apabila tersedia anggaran bertahap (\textit{multi-stage capacity policy}), urutan ekspansi paling optimal adalah: Tahap~1 menambah $1$ mesin di WS2 ($\rho_2: 99{,}0\% \to 66{,}0\%$), Tahap~2 di WS4 ($\rho_4: 97{,}3\% \to 73{,}0\%$), dan Tahap~3 di WS1 ($\rho_1: 96{,}0\% \to 72{,}0\%$). Selain kebijakan modal, \textbf{alternatif kebijakan operasional tanpa biaya modal (\textit{zero-capex policy})} yang dapat dievaluasi lanjutan adalah mengganti aturan antrean FIFO menjadi \textit{Shortest Processing Time} (SPT) atau \textit{Earliest Due Date} (EDD) serta pengendalian WIP berbasis CONWIP.

\begin{table}[H]
\centering
\small
\setlength{\tabcolsep}{4pt}
\caption{Matriks perbandingan alternatif \textit{Decision Policy} untuk Soal 10.2 dan Soal 10.4.}
\begin{tabular}{clll}
\toprule
\textbf{Kasus} & \textbf{Alternatif Decision Policy} & \textbf{Dampak / Performa} & \textbf{Status Rekomendasi} \\
\midrule
10.2 & Policy 1: $1$ Server Cepat (Zippytel) & Delay $3{,}9732$ mnt; risiko titik gagal tunggal. & Opsi jika biaya jauh lebih rendah \\
10.2 & Policy 2: $2$ Server Paralel (Klunkytel) & Delay $3{,}7411$ mnt; variansi lebih kecil. & Direkomendasikan (selisih $< d^*$) \\
10.4 & Policy A: +1 Mesin WS1 $[4,2,4,3,1]$ & Delay $10{,}3555$ jam ($-17{,}0\%$); $S^2 = 33{,}8$. & Tidak prioritas 1 \\
\textbf{\color{DarkGreen}10.4} & \textbf{\color{DarkGreen}Policy B: +1 Mesin WS2 $[3,3,4,3,1]$} & \textbf{\color{DarkGreen}Delay $8{,}0321$ jam ($-35{,}6\%$); $S^2 = 4{,}02$.} & \textbf{\color{DarkGreen}UTAMA (Unggul $> d^*$)} \\
10.4 & Policy C: +1 Mesin WS4 $[3,2,4,4,1]$ & Delay $9{,}3348$ jam ($-25{,}2\%$); terbaik 1 rep. & Prioritas tahap 2 \\
10.4 & Policy D: Bertahap + SPT/CONWIP & Hilangkan \textit{bottleneck} WS2 $\to$ WS4 $\to$ WS1. & Strategi jangka panjang \\
\bottomrule
\end{tabular}
\end{table}

\subbab{6.4}{Evaluasi Penggunaan JaamSim dan Excel}
Kombinasi JaamSim 2026-05 dan Microsoft Excel memberikan alur kerja pemodelan dan analisis yang cepat, transparan, dan mudah diaudit. JaamSim menyelesaikan seluruh eksperimen validasi dan ratusan replikasi 800-jam hanya dalam $73{,}15$ detik dengan keluaran mentah \texttt{.dat}/\texttt{.rep} terstruktur tanpa \texttt{NaN}. Microsoft Excel memastikan setiap kalkulasi statistik dapat diverifikasi langsung melalui formula aktif dengan $0$ galat formula. Proses validasi juga menegaskan pentingnya memastikan simulasi telah dieksekusi sampai selesai sebelum membaca atau menangkap tampilan GUI agar tidak menampilkan status inisialisasi \texttt{NaN}.

\subbab{6.5}{Keterbatasan Model dan Eksperimen}
Beberapa keterbatasan studi ini adalah: (1) pembatasan kandidat Soal 10.4 pada WS1, WS2, dan WS4 mengikuti penyaringan awal satu replikasi Fig.~2.46; (2) periode \textit{warm-up} $80$ jam pada stasiun berutilisasi $97\text{--}99\%$ masih berpotensi menyisakan sedikit efek transien awal; (3) ketiadaan CRN pada eksperimen independen menuntut jumlah replikasi relatif besar pada konfigurasi bervariansi tinggi; serta (4) model belum menyertakan kerusakan mesin, waktu \textit{setup}, kapasitas \textit{buffer} terbatas, dan biaya investasi mesin.

% ==============================================================================
% BAB VII — KESIMPULAN DAN SARAN
% ==============================================================================
\bab{BAB VII}{KESIMPULAN DAN SARAN}

\subbab{7.1}{Kesimpulan Soal 10.2}
Berdasarkan simulasi JaamSim 2026-05 dan analisis Excel terhadap $100$ pelanggan pertama: (1) Paired-$t$ 90\% CI ($n_1=n_2=5$ independen tanpa CRN) menghasilkan $[-1{,}2717;\; 4{,}4207]$ menit (memuat $0$); (2) Welch-$t$ 90\% CI ($n_1=5, n_2=10, df=9$) menghasilkan $[-3{,}3465;\; 2{,}6142]$ menit (memuat $0$), membuktikan sampel kecil belum cukup memisahkan kedua sistem; dan (3) Prosedur $\mathcal{DD}$ ($n_0=20, P^*=0{,}90, d^*=0{,}40$ mnt, $h_1=1{,}896$) memilih \textbf{Klunkytel} ($N_2=65, \tilde{X}_2 = 3{,}7411$ mnt) atas Zippytel ($N_1=133, \tilde{X}_1 = 3{,}9732$ mnt), sangat selaras dengan acuan Law ($3{,}70$ vs. $4{,}13$ mnt), dengan catatan bahwa selisih $0{,}2321$ mnt masih berada di dalam \textit{indifference zone} $d^* = 0{,}40$ mnt.

\subbab{7.2}{Kesimpulan Soal 10.4}
Berdasarkan simulasi \textit{job-shop} lima stasiun kerja (\textit{warm-up} $80$ jam, pengamatan $720$ jam): (1) model \textit{baseline} $[3,2,4,3,1]$ tervalidasi pada rata-rata $12{,}4718$ jam ($20$ replikasi) dengan WS2 ($97{,}0\%$; teoritis $99{,}0\%$) sebagai \textit{bottleneck} terberat; (2) Prosedur $\mathcal{DD}$ ($k=3, n_0=20, P^*=0{,}90, d^*=1{,}0$ jam, $h_1=2{,}342$) merekomendasikan secara meyakinkan \textbf{Alternatif B: penambahan $1$ mesin pada WS2 ($[3,3,4,3,1]$)} dengan $\tilde{X}_2(23) = 8{,}0321$ jam (turun $35{,}6\%$ dari \textit{baseline}, unggul $1{,}30$ jam $> d^*$ dari Alt~C +WS4 sebesar $9{,}3348$ jam dan $2{,}32$ jam dari Alt~A +WS1 sebesar $10{,}3555$ jam); dan (3) temuan ini membalikkan peringkat tentatif satu replikasi pada akhir \textit{Section 2.7.3}.

\subbab{7.3}{Saran Pengembangan}
Pengembangan lanjutan yang disarankan meliputi: (1) mengikutsertakan seluruh $k = 5$ stasiun kerja langsung ke Prosedur $\mathcal{DD}$ sesuai moral \textit{Example 10.1}; (2) mengevaluasi kebijakan ekspansi bertahap multi-mesin (WS2 $\to$ WS4 $\to$ WS1) bersama analisis biaya investasi dan aturan antrean alternatif (SPT/EDD/CONWIP); (3) menerapkan teknik reduksi variansi CRN bersama prosedur seleksi Nelson--Matejcik dan uji sensitivitas $d^*$ lebih kecil; serta (4) menambahkan parameter realisme pabrik seperti MTBF/MTTR mesin, waktu \textit{setup}, dan analisis \textit{warm-up} berbasis metode grafis Welch.

% ==============================================================================
% DAFTAR PUSTAKA
% ==============================================================================
\bab{DAFTAR PUSTAKA}{}
\vspace{-10pt}
\begin{thebibliography}{9}
\bibitem{banks2010}
Banks, J., Carson, J. S., Nelson, B. L., \& Nicol, D. M. (2010). \textit{Discrete-Event System Simulation} (5th ed.). Pearson Education.
\bibitem{dd1975}
Dudewicz, E. J., \& Dalal, S. R. (1975). Allocation of observations in ranking and selection with unequal variances. \textit{Sankhya: The Indian Journal of Statistics, Series B}, 37(1), 28--78.
\bibitem{jaamsim2026}
JaamSim Development Team. (2026). \textit{JaamSim User Manual and Reference Guide (Version 2026-05)}. \url{https://jaamsim.com/}.
\bibitem{law2015}
Law, A. M. (2015). \textit{Simulation Modeling and Analysis} (5th ed.). McGraw-Hill Education. (Example 10.1; Sections 2.7, 10.2, 10.4.1; Appendix 10B Table 10.11; Problems 10.2 \& 10.4, pp. 603--604).
\bibitem{nm1995}
Nelson, B. L., \& Matejcik, F. J. (1995). Using common random numbers for indifference-zone selection and multiple comparisons in simulation. \textit{Management Science}, 41(12), 1935--1945.
\bibitem{welch1938}
Welch, B. L. (1938). The significance of the difference between two means when the population variances are unequal. \textit{Biometrika}, 29(3/4), 350--362.
\end{thebibliography}

% ==============================================================================
% LAMPIRAN A, B, C
% ==============================================================================
\bab{LAMPIRAN A}{DATA MENTAH REPLIKASI PILOT (TAHAP 1)}
Tabel~\ref{tab:appa} menyajikan $20$ observasi pilot Tahap~1 dari JaamSim 2026-05 untuk Soal 10.2(c) dan Soal 10.4. Data lengkap Tahap~2 tersimpan pada berkas \texttt{.dat} di direktori \texttt{OUTPUT/} dan keempat workbook Excel.

\begin{table}[H]
\centering
\scriptsize
\setlength{\tabcolsep}{4pt}
\caption{Data mentah $20$ replikasi pilot (Tahap 1) hasil JaamSim 2026-05 untuk Soal 10.2(c) dan Soal 10.4.}
\label{tab:appa}
\begin{tabular}{ccccccc}
\toprule
\textbf{Rep} & \textbf{10.2c Zippytel} & \textbf{10.2c Klunkytel} & \textbf{10.4 Baseline} & \textbf{10.4 Alt A (+WS1)} & \textbf{10.4 Alt B (+WS2)} & \textbf{10.4 Alt C (+WS4)} \\
\midrule
""" + rows_app_a + r"""
\bottomrule
\end{tabular}
\end{table}

\bab{LAMPIRAN B}{DOKUMENTASI FORMULA AKTIF MICROSOFT EXCEL}
Seluruh empat buku kerja Excel telah diverifikasi melalui Microsoft Excel COM (\texttt{CalculateFullRebuild}) dengan $0$ galat formula.

\begin{table}[H]
\centering
\footnotesize
\caption{Ringkasan formula Excel aktif pada keempat buku kerja analisis.}
\begin{tabular}{lll}
\toprule
\textbf{Workbook} & \textbf{Metrik Statistik} & \textbf{Formula Excel Aktif} \\
\midrule
\texttt{Analysis\_Paired\_t.xlsx} & Rata-rata \& Variansi & \texttt{=AVERAGE(D7:D11)} ; \texttt{=VAR.S(D7:D11)} \\
\texttt{Analysis\_Paired\_t.xlsx} & Nilai Kritis $t$ (90\%) & \texttt{=T.INV.2T(G8, G12)} \\
\texttt{Analysis\_Welch\_t.xlsx} & Derajat Kebebasan $\hat{f}$ & \texttt{=ROUND((G11\textasciicircum 2)/((E11\textasciicircum 2)/(E7-1)+(F11\textasciicircum 2)/(F7-1)),0)} \\
\texttt{Analysis\_DD\_10\_2.xlsx} & Total Replikasi $N_i$ & \texttt{=MAX(\$D\$5+1, ROUNDUP((\$J\$5\textasciicircum 2*D9)/(\$H\$5\textasciicircum 2),0))} \\
\texttt{Analysis\_DD\_10\_2.xlsx} & Weighted Mean $\tilde{X}_i$ & \texttt{=J9*C9 + K9*I9} \\
\texttt{Analysis\_DD\_10\_4.xlsx} & Alternatif Terbaik & \texttt{=INDEX(A9:A11, MATCH(MIN(L9:L11), L9:L11, 0))} \\
\bottomrule
\end{tabular}
\end{table}

\bab{LAMPIRAN C}{KONFIGURASI .CFG DAN BUKTI VALIDASI .REP JAAMSIM}
Berikut kutipan langsung dari laporan resmi \texttt{.rep} JaamSim 2026-05 yang membuktikan $0$ \texttt{NaN}, tepat $100$ pelanggan pada Soal 10.2, dan $720$ jam periode statistik pasca-\textit{warm-up} $80$ jam pada Soal 10.4.

\begin{lstlisting}
=== BUKTI VALIDASI .REP SOAL 10.2 (Zippytel_Validation_1Rep.rep) ===
""" + z_rep_lines + r"""

=== BUKTI VALIDASI .REP SOAL 10.4 (Baseline_Validation_1Rep.rep) ===
""" + b_rep_lines + r"""

=== CUPLIKAN INTI AltB_WS2.cfg (JAAMSIM 2026-05) ===
Simulation InitializationDuration { 80 h }
Simulation RunDuration { 720 h }
ResWS1 Capacity { 3 } | ResWS2 Capacity { 3 } | ResWS3 Capacity { 4 } | ResWS4 Capacity { 3 } | ResWS5 Capacity { 1 }
Simulation RunOutputList { { '0.30*[StatType1].SampleAverage/1[h] + 0.50*[StatType2].SampleAverage/1[h] + 0.20*[StatType3].SampleAverage/1[h]' } ... }
\end{lstlisting}

\end{document}
"""
    # Otomatis bungkus seluruh tabel di dalam body dengan \resizebox{\textwidth}{!}{...} agar 0 overfull
    import re
    def wrap_tabular(m):
        block = m.group(0)
        if "\\begin{titlepage}" in block:
            return block
        return "\\resizebox{\\textwidth}{!}{%\n" + block + "\n}"

    parts = tex.split("\\end{titlepage}", 1)
    parts[1] = re.sub(r"\\begin\{tabular\}.*?\\end\{tabular\}", wrap_tabular, parts[1], flags=re.DOTALL)
    return parts[0] + "\\end{titlepage}" + parts[1]


def main():
    data = json.loads(JSON_PATH.read_text(encoding="utf-8"))
    tex_path = FINAL_DIR / "Combined_Report.tex"
    pdf_path = FINAL_DIR / "Combined_Report.pdf"
    docx_path = FINAL_DIR / "Combined_Report.docx"
    if docx_path.exists():
        docx_path.unlink()

    tex_path.write_text(build_tex(data), encoding="utf-8")
    print(f"Tersimpan: {tex_path}")

    # Kompilasi 2x agar TOC, LOF, LOT, dan seluruh \ref akurat
    for run_i in (1, 2):
        r = subprocess.run(
            ["pdflatex", "--disable-installer", "-interaction=nonstopmode", tex_path.name],
            cwd=str(FINAL_DIR),
            capture_output=True,
            text=True,
        )
        if r.returncode != 0:
            print(r.stdout[-2500:])
            raise RuntimeError(f"pdflatex gagal pada pass {run_i}")
        if run_i == 2:
            for line in r.stdout.splitlines():
                if any(k in line for k in ("Output written", "Warning", "Overfull", "Error")):
                    print(" ", line)

    for ext in (".aux", ".log", ".out", ".toc", ".lof", ".lot"):
        f = tex_path.with_suffix(ext)
        if f.exists():
            f.unlink()

    doc = pymupdf.open(pdf_path)
    total = len(doc)
    bab1_p = None
    pustaka_p = None
    for i, page in enumerate(doc, 1):
        lines = [l.strip() for l in page.get_text("text").splitlines() if l.strip()]
        top = " ".join(lines[:4])
        if bab1_p is None and "BAB I" in top and "PENDAHULUAN" in top:
            bab1_p = i
        if bab1_p is not None and pustaka_p is None and "DAFTAR PUSTAKA" in top and i > bab1_p:
            pustaka_p = i
        if any(k in top for k in ("LAPORAN PROJECT", "ABSTRAK", "KATA PENGANTAR", "Daftar Isi", "Daftar Gambar", "BAB ", "DAFTAR PUSTAKA", "LAMPIRAN")):
            print(f"PDF p.{i:>2} -> {lines[:3]}")
    doc.close()
    main_pages = (pustaka_p - bab1_p) if (bab1_p and pustaka_p) else 0
    print("=" * 80)
    print(f"PDF LaTeX SELESAI: {pdf_path}")
    print(f"Total halaman PDF             : {total} halaman")
    print(f"TOTAL ISI UTAMA (BAB I - VII) : {main_pages} halaman (target minimal: 21 halaman)")
    print("=" * 80)


if __name__ == "__main__":
    main()
