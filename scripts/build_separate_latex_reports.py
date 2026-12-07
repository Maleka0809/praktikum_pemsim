"""
Membangun laporan LaTeX terpisah dan mengompilasinya ke PDF untuk masing-masing soal:
1. SIMULATION_PROJECT/SOAL_10_2/REPORT/Report_10_2.tex & Report_10_2.pdf
2. SIMULATION_PROJECT/SOAL_10_4/REPORT/Report_10_4.tex & Report_10_4.pdf
"""

import json
import re
import subprocess
from pathlib import Path
import pymupdf


BASE_DIR = Path(__file__).resolve().parent.parent
PROJ_DIR = BASE_DIR / "SIMULATION_PROJECT"
JSON_PATH = PROJ_DIR / "verified_results.json"


def f_id(v, dec=4):
    return f"{v:.{dec}f}".replace(".", ",")


def wrap_tables(tex: str) -> str:
    def _wrap(m):
        return "\\resizebox{\\textwidth}{!}{%\n" + m.group(0) + "\n}"
    parts = tex.split("\\begin{document}", 1)
    parts[1] = re.sub(r"\\begin\{tabular\}.*?\\end\{tabular\}", _wrap, parts[1], flags=re.DOTALL)
    return parts[0] + "\\begin{document}" + parts[1]


PREAMBLE = r"""\documentclass[11pt,a4paper]{article}

\usepackage[utf8]{inputenc}
\usepackage[T1]{fontenc}
\usepackage[indonesian]{babel}
\usepackage[a4paper,top=2.5cm,bottom=2.5cm,left=2.8cm,right=2.5cm]{geometry}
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
    urlcolor=BlueAccent
}

\linespread{1.28}
\setlength{\parindent}{0pt}
\setlength{\parskip}{6pt}
\setlength{\emergencystretch}{3em}

\pagestyle{fancy}
\fancyhf{}
\fancyhead[L]{\footnotesize\color{gray} Pemodelan dan Simulasi (Kelas E) --- Averill M. Law}
\fancyhead[R]{\footnotesize\color{gray} JaamSim 2026-05 \& Microsoft Excel}
\fancyfoot[C]{\small\thepage}
\renewcommand{\headrulewidth}{0.4pt}

\lstset{
    basicstyle=\ttfamily\footnotesize,
    backgroundcolor=\color{CodeBg},
    frame=single,
    rulecolor=\color{BorderGray},
    breaklines=true,
    showstringspaces=false
}

\newcommand{\kesimpulanbox}[2]{%
    \par\vspace{6pt}\noindent
    \fcolorbox{DarkGreen}{LightGreenBg}{%
        \parbox{\dimexpr\linewidth-2\fboxsep-2\fboxrule\relax}{%
            \textbf{\color{DarkGreen}#1}\par\vspace{3pt}\small #2%
        }%
    }\par\vspace{8pt}%
}
"""


def build_report_10_2(data: dict) -> str:
    s2 = data["soal_10_2"]
    pa, pb, pc = s2["part_a"], s2["part_b"], s2["part_c"]
    z_dd = pc["systems"]["Zippytel"]
    k_dd = pc["systems"]["Klunkytel"]
    val = data["validation_1rep"]
    diff_dd2 = abs(z_dd["X_tilde"] - k_dd["X_tilde"])

    rows_a = "\n".join(
        f"        {i+1} & {f_id(pa['X1'][i], 6)} & {f_id(pa['X2'][i], 6)} & {('+' if pa['Z'][i]>=0 else '')}{f_id(pa['Z'][i], 6)} \\\\"
        for i in range(5)
    )
    rows_b = "\n".join(
        f"        {i+1} & {(f_id(pb['X1'][i], 6) if i < 5 else '---')} & {f_id(pb['X2'][i], 6)} \\\\"
        for i in range(10)
    )
    rows_pilot = "\n".join(
        f"        {i+1} & {f_id(z_dd['stage1'][i], 4)} & {f_id(k_dd['stage1'][i], 4)} \\\\"
        for i in range(20)
    )

    body = r"""
\begin{document}

\noindent
\textbf{\color{NavyPrimary}Project Kelompok Kelas E --- Pemodelan dan Simulasi}\\
Maleka Ghaniya (NRP 5025241189) \quad|\quad Denzel Daniels (NRP 502524228)
\par\vspace{4pt}\hrule\vspace{10pt}

\begin{center}
    {\Large\bfseries\color{NavyPrimary} LAPORAN ANALISIS SOAL 10.2}\\[3pt]
    {\large\bfseries Perbandingan Sistem Antrean Zippytel ($M/M/1$) vs. Klunkytel ($M/M/2$)}\\[3pt]
    {\small\itshape Averill M. Law, Simulation Modeling and Analysis (hlm. 603) --- JaamSim 2026-05 \& Microsoft Excel}
\end{center}
\vspace{6pt}

\section{Business Process Layanan dan Deskripsi Soal 10.2}
Soal 10.2 (\textit{Example 10.1}, Law hlm. 603) memodelkan \textbf{\textit{Business Process} layanan pelanggan} pada pusat layanan dengan dua opsi arsitektur kapasitas. Alur bisnis dimulai saat pelanggan tiba secara acak, mengantre pada satu antrean FIFO apabila server sedang sibuk, memperoleh pelayanan hingga selesai, lalu keluar dari sistem. \textbf{Zippytel ($M/M/1$)} menggunakan $1$ server berkecepatan tinggi (mean layanan $0{,}9$ menit), sedangkan \textbf{Klunkytel ($M/M/2$)} menggunakan $2$ server paralel berkecepatan separuh (masing-masing mean $1{,}8$ menit) dengan satu antrean FIFO bersama. Keduanya memiliki utilisasi identik $\rho = 0{,}90$ dan dimulai dari kondisi kosong dan \textit{idle}.

Ukuran performa per replikasi adalah rata-rata waktu tunggu dalam antrean (\textit{delay in queue}) untuk \textbf{$100$ pelanggan pertama}, yaitu $X_{1j}$ (Zippytel) dan $X_{2j}$ (Klunkytel), dengan selisih ekspektasi $\zeta = d_Z(100) - d_K(100)$. Nilai acuan teoritis pada \textit{Example 10.1} adalah $d_Z(100) = 4{,}13$ menit, $d_K(100) = 3{,}70$ menit, dan $\zeta = 0{,}43$ menit.

\section{Input Analysis dan Tools yang Digunakan}
\textit{Input Analysis} memetakan dua sumber keacakan utama sistem: (1) waktu antar-kedatangan pelanggan berdistribusi Eksponensial mean $1{,}0$ menit ($\text{CV} = 1$, proses Poisson); dan (2) waktu pelayanan berdistribusi Eksponensial mean $0{,}9$ menit untuk Zippytel serta $1{,}8$ menit per server untuk Klunkytel. Perangkat lunak yang digunakan adalah \textbf{JaamSim 2026-05} untuk simulasi kejadian diskrit dan \textbf{Microsoft Excel} (\texttt{Analysis\_Paired\_t.xlsx}, \texttt{Analysis\_Welch\_t.xlsx}, \texttt{Analysis\_DD\_10\_2.xlsx}) untuk perhitungan statistik berformula aktif (terverifikasi $0$ galat formula).

\begin{table}[H]
\centering
\small
\caption{Ringkasan parameter masukan dan komponen JaamSim untuk Soal 10.2.}
\begin{tabular}{lll}
\toprule
\textbf{Parameter} & \textbf{Zippytel ($M/M/1$)} & \textbf{Klunkytel ($M/M/2$)} \\
\midrule
Interarrival Time & Eksponensial, mean $1{,}0$ menit & Eksponensial, mean $1{,}0$ menit \\
Service Time & Eksponensial, mean $0{,}9$ menit & Eksponensial, mean $1{,}8$ menit/server \\
Kapasitas \& Antrean & $1$ \texttt{Server}, FIFO & \texttt{Resource} (\texttt{Capacity=2}) + \texttt{Seize/Release}, FIFO \\
Kondisi Berhenti & \texttt{MaxNumber = 100} pelanggan & \texttt{MaxNumber = 100} pelanggan \\
Validasi 1-Rep (.rep) & """ + f_id(val["zippytel_delay_min"], 4) + r""" mnt ($N=100$, 0 \texttt{NaN}) & """ + f_id(val["klunkytel_delay_min"], 4) + r""" mnt ($N=100$, 0 \texttt{NaN}) \\
\bottomrule
\end{tabular}
\end{table}

\section{Model Simulasi di JaamSim}
Model Zippytel (\texttt{SOAL\_10\_2/MODEL/Soal\_10\_2\_Zippytel.cfg}) dibangun dengan alur \texttt{ArrivalGen} $\to$ \texttt{WaitQueue} $\to$ \texttt{Zippytel\_Server} $\to$ \texttt{Sink}. Model Klunkytel (\texttt{SOAL\_10\_2/MODEL/Soal\_10\_2\_Klunkytel.cfg}) menggunakan alur \texttt{ArrivalGen} $\to$ \texttt{WaitQueue} $\to$ \texttt{Seize\_Server} (\texttt{Klunkytel\_Servers}, \texttt{Capacity=2}) $\to$ \texttt{Service\_Delay} $\to$ \texttt{Release\_Server} $\to$ \texttt{Sink}. Output tiap replikasi direkam otomatis melalui \texttt{RunOutputList \{ \{ '[WaitQueue].AverageQueueTime / 1[min]' \} \}} ke berkas \texttt{.dat} terpisah di \texttt{SOAL\_10\_2/OUTPUT/}.

\section{Output Analysis}

\subsection{Bagian (a): Paired-$t$ 90\% Confidence Interval ($n_1 = n_2 = 5$)}
Dijalankan $5$ replikasi independen per sistem tanpa \textit{Common Random Numbers} (CRN); pasangan $Z_j = X_{1j} - X_{2j}$ dibentuk berdasarkan indeks replikasi $j=1,\dots,5$ sesuai instruksi soal ($df = 4$, $t_{4,\,0{,}95} = 2{,}131847$):
\[
    \text{CI}_{90\%}(\zeta) = \bar{Z}(5) \pm t_{4,\,0{,}95}\sqrt{\frac{S_Z^2(5)}{5}}.
\]

\begin{table}[H]
\centering
\small
\caption{Hasil $5$ replikasi independen JaamSim dan Paired-$t$ 90\% CI Soal 10.2(a).}
\begin{tabular}{cccc}
\toprule
\textbf{Rep ($j$)} & \textbf{$X_{1j}$ Zippytel (mnt)} & \textbf{$X_{2j}$ Klunkytel (mnt)} & \textbf{$Z_j = X_{1j} - X_{2j}$ (mnt)} \\
\midrule
""" + rows_a + r"""
\midrule
\multicolumn{3}{l}{$\bar{Z}(5)$ \;|\; $S_Z^2(5)$ \;|\; $\text{SE}$ \;|\; $\text{HW}$} & """ + f_id(pa["Z_bar"], 4) + r""" \;|\; """ + f_id(pa["S2_Z"], 4) + r""" \;|\; """ + f_id(pa["SE"], 4) + r""" \;|\; """ + f_id(pa["half_width"], 4) + r""" \\
\multicolumn{3}{l}{\textbf{\color{DarkGreen}CI 90\% untuk $\zeta$}} & \textbf{\color{DarkGreen}$[""" + f_id(pa["CI_lower"], 6) + r""";\; """ + f_id(pa["CI_upper"], 6) + r"""]$} \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{../../FINAL_REPORT/figures/xl_paired_t.png}
\caption{Perhitungan formula aktif Paired-$t$ 90\% CI pada \texttt{Analysis\_Paired\_t.xlsx}.}
\end{figure}

Karena CI 90\% $= [-1{,}2717;\; 4{,}4207]$ menit memuat $0$, belum terdapat bukti statistik signifikan pada taraf $90\%$ bahwa kedua sistem berbeda.

\subsection{Bagian (b): Welch-$t$ 90\% Confidence Interval ($n_1 = 5$, $n_2 = 10$)}
Dijalankan sampel independen baru ($n_1=5$ Zippytel, $n_2=10$ Klunkytel) dengan pendekatan Welch-$t$ dan pembulatan derajat kebebasan $\hat{f} = 9{,}1399 \to df = 9$ ($t_{9,\,0{,}95} = 1{,}833113$).

\begin{table}[H]
\centering
\small
\caption{Data replikasi independen dan hasil Welch-$t$ 90\% CI Soal 10.2(b).}
\begin{tabular}{ccc}
\toprule
\textbf{Rep ($j$)} & \textbf{Zippytel $X_{1j}$ ($n_1=5$)} & \textbf{Klunkytel $X_{2j}$ ($n_2=10$)} \\
\midrule
""" + rows_b + r"""
\midrule
$\bar{X}_i$ \;|\; $S_i^2$ & """ + f_id(pb["X1_bar"], 4) + r""" \;|\; """ + f_id(pb["S2_1"], 4) + r""" & """ + f_id(pb["X2_bar"], 4) + r""" \;|\; """ + f_id(pb["S2_2"], 4) + r""" \\
Selisih \;|\; $df$ \;|\; $\text{HW}$ & \multicolumn{2}{c}{""" + f_id(pb["diff"], 4) + r""" mnt \;|\; $df = 9$ \;|\; $\text{HW} = """ + f_id(pb["half_width"], 4) + r"""$ mnt} \\
\textbf{\color{DarkGreen}CI 90\% untuk $\zeta$} & \multicolumn{2}{c}{\textbf{\color{DarkGreen}$[""" + f_id(pb["CI_lower"], 6) + r""";\; """ + f_id(pb["CI_upper"], 6) + r"""]$ menit}} \\
\bottomrule
\end{tabular}
\end{table}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{../../FINAL_REPORT/figures/xl_welch_t.png}
\caption{Perhitungan formula aktif Welch-$t$ 90\% CI pada \texttt{Analysis\_Welch\_t.xlsx}.}
\end{figure}

Interval $[-3{,}3465;\; 2{,}6142]$ menit juga memuat $0$, menegaskan ketidakpastian tinggi pada ukuran sampel kecil.

\subsection{Bagian (c): Prosedur Dudewicz--Dalal ($\mathcal{DD}$)}
Dengan $k=2$, $n_0=20$, $P^*=0{,}90$, $d^*=0{,}40$ menit, dan $h_1=1{,}896$ (Tabel 10.4 / 10.11 Law), diperoleh kebutuhan total replikasi $N_1 = 133$ (+113) untuk Zippytel dan $N_2 = 65$ (+45) untuk Klunkytel.

\begin{table}[H]
\centering
\small
\caption{Hasil Prosedur Dudewicz--Dalal ($\mathcal{DD}$) JaamSim untuk Soal 10.2(c).}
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
\includegraphics[width=0.98\textwidth]{../../FINAL_REPORT/figures/xl_dd_10_2.png}
\caption{Perhitungan aktif Prosedur $\mathcal{DD}$ pada \texttt{Analysis\_DD\_10\_2.xlsx}.}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{../../FINAL_REPORT/figures/grafik_soal_10_2.png}
\caption{Visualisasi CI 90\% Paired-$t$/Welch-$t$ dan hasil Prosedur $\mathcal{DD}$ Soal 10.2.}
\end{figure}

\section{Rekomendasi Decision Policy dan Kesimpulan}
\kesimpulanbox{Rekomendasi Decision Policy --- Soal 10.2}{
Prosedur $\mathcal{DD}$ memilih \textbf{Klunkytel ($M/M/2$)} dengan $\tilde{X}_2(65) = \mathbf{""" + f_id(k_dd["X_tilde"], 4) + r"""\text{ menit}}$ vs. Zippytel $\tilde{X}_1(133) = """ + f_id(z_dd["X_tilde"], 4) + r"""\text{ menit}$ (sangat dekat dengan acuan Law $3{,}70$ dan $4{,}13$ menit). Karena selisih teramati $""" + f_id(diff_dd2, 4) + r"""$ menit masih lebih kecil dari \textit{indifference zone} $d^* = 0{,}40$ menit, rekomendasi kebijakan terbaik adalah memilih \textbf{Klunkytel} apabila prioritas utama adalah meminimalkan delay dan menghindari \textit{single point of failure}, namun manajemen tetap dapat memilih \textbf{Zippytel} sebagai alternatif kebijakan bila biaya pengadaan $2$ server jauh lebih mahal karena perbedaan delay tidak melampaui ambang praktis $0{,}40$ menit.
}

\section*{Lampiran Data Pilot Tahap 1 ($n_0 = 20$)}
\begin{table}[H]
\centering
\scriptsize
\caption{Data $20$ replikasi pilot (Tahap 1) Soal 10.2(c) dari JaamSim 2026-05.}
\begin{tabular}{ccc}
\toprule
\textbf{Rep} & \textbf{Zippytel (mnt)} & \textbf{Klunkytel (mnt)} \\
\midrule
""" + rows_pilot + r"""
\bottomrule
\end{tabular}
\end{table}

\end{document}
"""
    return wrap_tables(PREAMBLE + body)


def build_report_10_4(data: dict) -> str:
    s4 = data["soal_10_4"]
    base = s4["baseline"]
    alts = s4["alternatives"]
    a_dd = alts["Alt A: Tambah Mesin WS 1"]
    b_dd = alts["Alt B: Tambah Mesin WS 2"]
    c_dd = alts["Alt C: Tambah Mesin WS 4"]
    val = data["validation_1rep"]

    rows_pilot = "\n".join(
        f"        {i+1} & {f_id(base['replications'][i], 4)} & {f_id(a_dd['stage1'][i], 4)} & {f_id(b_dd['stage1'][i], 4)} & {f_id(c_dd['stage1'][i], 4)} \\\\"
        for i in range(20)
    )

    body = r"""
\begin{document}

\noindent
\textbf{\color{NavyPrimary}Project Kelompok Kelas E --- Pemodelan dan Simulasi}\\
Maleka Ghaniya (NRP 5025241189) \quad|\quad Denzel Daniels (NRP 502524228)
\par\vspace{4pt}\hrule\vspace{10pt}

\begin{center}
    {\Large\bfseries\color{NavyPrimary} LAPORAN ANALISIS SOAL 10.4}\\[3pt]
    {\large\bfseries Peningkatan Kapasitas Sistem Manufaktur Job-Shop (\textit{Section 2.7}) dengan Prosedur $\mathcal{DD}$}\\[3pt]
    {\small\itshape Averill M. Law, Simulation Modeling and Analysis (hlm. 604) --- JaamSim 2026-05 \& Microsoft Excel}
\end{center}
\vspace{6pt}

\section{Business Process Manufaktur dan Deskripsi Soal 10.4}
Soal 10.4 (Law \textit{Section 2.7}, hlm. 604) memodelkan \textbf{\textit{Business Process} industri manufaktur \textit{job-shop} berbasis pesanan (\textit{make-to-order})} dengan lima stasiun kerja (WS1--WS5) berkapasitas mesin awal $[3, 2, 4, 3, 1]$. Alur proses bisnis mencakup lima tahap \textit{end-to-end}: (1) penerimaan order masuk rata-rata $4$ \textit{job}/jam; (2) klasifikasi bauran produk ke dalam Tipe 1 ($30\%$, $4$ operasi), Tipe 2 ($50\%$, $3$ operasi), atau Tipe 3 ($20\%$, $5$ operasi); (3) antrean bersama berdisiplin FIFO di tiap stasiun kerja; (4) pemrosesan multi-tahap berdistribusi 2-Erlang sesuai rute masing-masing produk; dan (5) penyelesaian produk jadi beserta pencatatan total waktu tunggu antrean (\textit{job total delay}) yang berdampak langsung pada \textit{lead time} dan WIP pabrik.

Berdasarkan satu replikasi di \textit{Section 2.7.3} (Fig.~2.46), WS1, WS2, dan WS4 tampak paling padat. Tujuan eksperimen adalah menerapkan Prosedur Dudewicz--Dalal ($\mathcal{DD}$, $k=3$, $n_0=20$, $P^*=0{,}90$, $d^*=1$ jam, \textit{warm-up} $80$ jam, pengamatan $720$ jam) untuk merekomendasikan lokasi terbaik penambahan $1$ mesin baru, membandingkannya dengan \textit{Section 2.7.3}, serta merumuskan peningkatan studi sesuai moral \textit{Example 10.1}.

\section{Input Analysis, Beban Kerja Teoritis, dan Tools}
\textit{Input Analysis} memetakan tiga kelompok variabel acak: waktu antar-kedatangan Eksponensial ($0{,}25$ jam), distribusi diskrit tipe produk ($0{,}30;\; 0{,}50;\; 0{,}20$), serta $12$ distribusi waktu pemesinan 2-Erlang (\texttt{GammaDistribution}, \texttt{Shape=2}, $\text{CV}=0{,}707$). Pemodelan dilakukan di \textbf{JaamSim 2026-05} dan analisis statistik di \textbf{Microsoft Excel} (\texttt{Analysis\_DD\_10\_4.xlsx}, $0$ galat formula).

\begin{table}[H]
\centering
\small
\caption{Rute, mean layanan 2-Erlang ($12$ operasi), dan utilisasi teoritis \textit{baseline} $[3,2,4,3,1]$.}
\begin{tabular}{clcccc}
\toprule
\textbf{Tipe (Prob.)} & \textbf{Rute \& Mean Layanan 2-Erlang (jam)} & \textbf{WS} & \textbf{Beban $W_k$} & \textbf{$m_k$} & \textbf{$\rho_k$ Teoritis} \\
\midrule
1 (0,30) & WS3 (0,50) $\to$ WS1 (0,60) $\to$ WS2 (0,85) $\to$ WS5 (0,50) & WS1 & 0,720 & 3 & 96,0\% \\
2 (0,50) & WS4 (1,10) $\to$ WS1 (0,80) $\to$ WS3 (0,75) & \textbf{\color{DarkGreen}WS2} & \textbf{\color{DarkGreen}0,495} & \textbf{\color{DarkGreen}2} & \textbf{\color{DarkGreen}99,0\%} \\
3 (0,20) & WS2 (1,20) $\to$ WS5 (0,25) $\to$ WS1 (0,70) $\to$ WS4 (0,90) $\to$ WS3 (1,00) & WS3 & 0,725 & 4 & 72,5\% \\
--- & \texttt{InitializationDuration = 80 h}, \texttt{RunDuration = 720 h} & WS4 & 0,730 & 3 & 97,3\% \\
--- & Laju kedatangan $\lambda = 4$ \textit{job}/jam & WS5 & 0,200 & 1 & 80,0\% \\
\bottomrule
\end{tabular}
\end{table}

\section{Model Simulasi dan Validasi Baseline}
Model dibangun di \texttt{SOAL\_10\_4/MODEL/} (\texttt{Baseline.cfg}, \texttt{AltA\_WS1.cfg}, \texttt{AltB\_WS2.cfg}, \texttt{AltC\_WS4.cfg}) dengan \texttt{Router} terpusat, $5$ baris stasiun (\texttt{Enter\_WSk} $\to$ \texttt{Q\_WSk} $\to$ \texttt{Seize\_WSk} $\to$ \texttt{Start\_WSk} $\to$ \texttt{Srv\_WSk} $\to$ \texttt{Rel\_WSk} $\to$ \texttt{Router}), dan ukuran performa berbobot $X_{ij} = 0{,}30\bar{D}_1 + 0{,}50\bar{D}_2 + 0{,}20\bar{D}_3$. Validasi 1-replikasi (\texttt{Baseline\_Validation\_1Rep.rep}) memastikan $0$ \texttt{NaN} ($""" + f_id(val["jobshop_baseline_delay_h"], 4) + r"""$ jam, \texttt{TotalTime = 720.0 h}). Validasi $20$ replikasi \textit{baseline} menghasilkan rata-rata delay $\mathbf{""" + f_id(base["mean"], 4) + r"""\text{ jam}}$ ($S = """ + f_id(base["sd"], 4) + r"""$ jam) dengan utilisasi WS1 $""" + f_id(base["mean_utils"][0]*100, 1) + r"""\%$, \textbf{WS2 $""" + f_id(base["mean_utils"][1]*100, 1) + r"""\%$}, WS3 $""" + f_id(base["mean_utils"][2]*100, 1) + r"""\%$, WS4 $""" + f_id(base["mean_utils"][3]*100, 1) + r"""\%$, dan WS5 $""" + f_id(base["mean_utils"][4]*100, 1) + r"""\%$, sangat cocok dengan profil teoritis.

\section{Output Analysis: Prosedur $\mathcal{DD}$ dan Perbandingan Sec. 2.7.3}
Dengan $k=3$, $n_0=20$, $P^*=0{,}90$, $d^*=1{,}0$ jam, dan $h_1=2{,}342$, hasil eksekusi JaamSim dan Excel disajikan pada tabel berikut.

\begin{table}[H]
\centering
\small
\caption{Hasil Prosedur Dudewicz--Dalal ($\mathcal{DD}$) JaamSim untuk Soal 10.4 ($h_1=2{,}342, d^*=1{,}0$ jam).}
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
\includegraphics[width=0.98\textwidth]{../../FINAL_REPORT/figures/xl_dd_10_4.png}
\caption{Perhitungan aktif Prosedur $\mathcal{DD}$ Soal 10.4 pada \texttt{Analysis\_DD\_10\_4.xlsx}.}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.98\textwidth]{../../FINAL_REPORT/figures/xl_dd_10_4_formulas.png}
\caption{Audit mode \textit{Show Formulas} pada \texttt{Analysis\_DD\_10\_4.xlsx} (0 galat formula).}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{../../FINAL_REPORT/figures/jaamsim_cmd_asli.jpg}
\caption{Tangkapan layar Command Prompt eksekusi langsung \texttt{JaamSim2026-05.exe} (0 \texttt{NaN}).}
\end{figure}

\begin{figure}[H]
\centering
\includegraphics[width=0.96\textwidth]{../../FINAL_REPORT/figures/grafik_soal_10_4.png}
\caption{Perbandingan hasil Prosedur $\mathcal{DD}$ terhadap Law \textit{Section 2.7.3} dan profil utilisasi WS1--WS5.}
\end{figure}

\section{Rekomendasi Decision Policy dan Peningkatan Studi}
\kesimpulanbox{Rekomendasi Decision Policy --- Soal 10.4}{
Rekomendasi \textit{decision policy} utama adalah \textbf{Alternatif B: menambah $1$ mesin di Stasiun Kerja 2 ($[3,3,4,3,1]$)}, yang menurunkan delay sebesar $35{,}6\%$ menjadi $\mathbf{""" + f_id(b_dd["X_tilde"], 4) + r"""\text{ jam}}$ ($N_2=23$, variansi anjlok dari $16{,}57$ ke $4{,}02$) dan unggul tegas $1{,}30$ jam ($> d^* = 1{,}0$ jam) atas Alt~C (+WS4, $9{,}3348$ jam). Hasil ini membalikkan peringkat tentatif satu replikasi pada akhir \textit{Section 2.7.3} (WS4 $7{,}5$ vs. WS2 $7{,}6$ jam). Untuk ekspansi bertahap, urutan prioritas paling efektif adalah \textbf{WS2 $\to$ WS4 $\to$ WS1}, disertai alternatif kebijakan operasional \textit{zero-capex} (aturan antrean SPT/EDD dan kontrol WIP CONWIP). Mengacu pada \textbf{moral Example 10.1}, studi dapat ditingkatkan dengan memasukkan seluruh $k=5$ workstation ke Prosedur $\mathcal{DD}$ tanpa penyaringan satu replikasi awal serta menerapkan CRN pada prosedur seleksi berkorelasi.
}

\section*{Lampiran Data Pilot Tahap 1 ($n_0 = 20$)}
\begin{table}[H]
\centering
\scriptsize
\caption{Data $20$ replikasi pilot (Tahap 1) Soal 10.4 dari JaamSim 2026-05 (jam).}
\begin{tabular}{ccccc}
\toprule
\textbf{Rep} & \textbf{Baseline} & \textbf{Alt A (+WS1)} & \textbf{Alt B (+WS2)} & \textbf{Alt C (+WS4)} \\
\midrule
""" + rows_pilot + r"""
\bottomrule
\end{tabular}
\end{table}

\end{document}
"""
    return wrap_tables(PREAMBLE + body)


def compile_tex(tex_path: Path):
    for i in (1, 2):
        r = subprocess.run(
            ["pdflatex", "--disable-installer", "-interaction=nonstopmode", tex_path.name],
            cwd=str(tex_path.parent),
            capture_output=True,
            text=True,
        )
        if r.returncode != 0:
            print(r.stdout[-2000:])
            raise RuntimeError(f"Gagal kompilasi {tex_path.name} (pass {i})")
    for ext in (".aux", ".log", ".out", ".toc"):
        f = tex_path.with_suffix(ext)
        if f.exists():
            f.unlink()
    pdf_path = tex_path.with_suffix(".pdf")
    doc = pymupdf.open(pdf_path)
    n = len(doc)
    doc.close()
    print(f"[OK] {tex_path.relative_to(BASE_DIR)} -> {pdf_path.name} ({n} halaman)")


def main():
    data = json.loads(JSON_PATH.read_text(encoding="utf-8"))

    p102 = PROJ_DIR / "SOAL_10_2" / "REPORT" / "Report_10_2.tex"
    p102.parent.mkdir(parents=True, exist_ok=True)
    p102.write_text(build_report_10_2(data), encoding="utf-8")
    compile_tex(p102)

    p104 = PROJ_DIR / "SOAL_10_4" / "REPORT" / "Report_10_4.tex"
    p104.parent.mkdir(parents=True, exist_ok=True)
    p104.write_text(build_report_10_4(data), encoding="utf-8")
    compile_tex(p104)


if __name__ == "__main__":
    main()
