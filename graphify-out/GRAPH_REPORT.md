# Graph Report - praktikum_pemsim  (2026-12-07)

## Corpus Check
- Corpus is ~47,111 words - fits in a single context window. You may not need a graph.

## Summary
- 369 nodes · 659 edges · 16 communities
- Extraction: 93% EXTRACTED · 7% INFERRED · 0% AMBIGUOUS · INFERRED: 48 edges (avg confidence: 0.92)
- Token cost: 0 input · 0 output

## Community Hubs (Navigation)
- JaamSim & LaTeX Pipeline
- Combined Report & DD Models
- Word Report Builder
- Final Report Charts & GUIs
- Obsidian Documentation & Audit
- Root Analysis Charts & CLI
- Excel Summary & DD Formulas
- Plot & Screenshot Generator
- Win32 GUI Screenshot Capture
- Root Excel Workbook Builder
- Project Excel Workbooks Builder
- Soal 10.2 Excel & Params
- Soal 10.4 Excel & Formulas
- Soal 10.2 Methodological Notes
- Zippytel JaamSim Components
- Soal 10.4 Architecture & Estimator

## God Nodes (most connected - your core abstractions)
1. `build_combined_report()` - 20 edges
2. `write_chapter_4_soal_10_2()` - 12 edges
3. `write_chapter_5_soal_10_4()` - 12 edges
4. `main()` - 10 edges
5. `00 Atlas — Documentation Index (Law 10.2 & 10.4)` - 10 edges
6. `add_styled_table()` - 9 edges
7. `main()` - 9 edges
8. `capture_model_gui()` - 8 edges
9. `main()` - 8 edges
10. `build_paired_t_xlsx()` - 8 edges

## Surprising Connections (you probably didn't know these)
- `SimPy Soal 10.2 Output (Paired-t [-2.64, 2.10], Welch-t [1.21, 8.95], DD Klunkytel 3.4120 min)` --semantically_similar_to--> `Part (c) Dudewicz-Dalal Procedure (k=2, n0=20, d*=0.40, h1=1.896; Klunkytel 3.7411 vs Zippytel 3.9732)`  [INFERRED] [semantically similar]
  simulasi_output.txt → docs/02 Soal 10.2 - ATM Zippytel vs Klunkytel.md
- `SimPy Soal 10.4 Output (Baseline 12.9802 h, DD Alt B +WS2 8.9176 h)` --semantically_similar_to--> `Alt B: +1 Machine WS2 [3,3,4,3,1] (N=23, X_tilde=8.0321 h, Selected Winner)`  [INFERRED] [semantically similar]
  simulasi_output.txt → docs/03 Soal 10.4 - Job-Shop 5 Stasiun.md
- `Law, Simulation Modeling and Analysis (pp. 603-604)` --semantically_similar_to--> `Law, A. M. (2015) Simulation Modeling and Analysis (5th ed.)`  [INFERRED] [semantically similar]
  Laporan_Simulasi_Law_10_2_dan_10_4.pdf → SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.pdf
- `Paired-t 90% Confidence Interval (n1=n2=5)` --semantically_similar_to--> `Paired-t 90% CI (Soal 10.2a)`  [INFERRED] [semantically similar]
  Laporan_Simulasi_Law_10_2_dan_10_4.pdf → SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.pdf
- `Welch-t 90% Confidence Interval (n1=5, n2=10)` --semantically_similar_to--> `Welch-t 90% CI (Soal 10.2b)`  [INFERRED] [semantically similar]
  Laporan_Simulasi_Law_10_2_dan_10_4.pdf → SIMULATION_PROJECT/FINAL_REPORT/Combined_Report.pdf

## Import Cycles
- None detected.

## Hyperedges (group relationships)
- **Job-Shop DD Selection Alternatives (Soal 10.4)** — simulation_project_final_report_combined_report_jobshop_baseline, simulation_project_final_report_combined_report_jobshop_alt_a_ws1, simulation_project_final_report_combined_report_jobshop_alt_b_ws2, simulation_project_final_report_combined_report_jobshop_alt_c_ws4, simulation_project_final_report_combined_report_dd_procedure [EXTRACTED 1.00]
- **Soal 10.2 Zippytel vs Klunkytel Statistical Analysis Suite** — simulation_project_final_report_combined_report_zippytel_model, simulation_project_final_report_combined_report_klunkytel_model, simulation_project_final_report_combined_report_paired_t, simulation_project_final_report_combined_report_welch_t, simulation_project_final_report_combined_report_dd_10_2_results [EXTRACTED 1.00]
- **Soal 10.4 Job-Shop Machine-Addition Alternatives Evaluated via Dudewicz-Dalal** — figures_excel_soal_10_4_dd_baseline, figures_excel_soal_10_4_dd_alt_a_ws1, figures_excel_soal_10_4_dd_alt_b_ws2, figures_excel_soal_10_4_dd_alt_c_ws4 [EXTRACTED 1.00]
- **Soal 10.2 Statistical Comparison Methods for Zippytel vs Klunkytel** — figures_excel_soal_10_2_ab_paired_t_ci, figures_excel_soal_10_2_ab_welch_t_ci, figures_excel_soal_10_2_c_dd_zippytel_mm1, figures_excel_soal_10_2_c_dd_klunkytel_mm2 [INFERRED 0.95]

## Communities (16 total, 0 thin omitted)

### Community 0 - "JaamSim & LaTeX Pipeline"
Cohesion: 0.08
Nodes (24): add_gui_flags(), main(), run_cfg_and_parse(), build_tex(), f_id(), main(), main(), make_jobshop_cfg() (+16 more)

### Community 1 - "Combined Report & DD Models"
Cohesion: 0.06
Nodes (38): Soal 10.2(c) DD Results (Klunkytel 3.7411 vs Zippytel 3.9732), Dudewicz-Dalal (DD) Procedure, Excel Workbooks (Soal_10.2_ab, Soal_10.2_c_DD, Soal_10.4_JobShop_DD, Ringkasan), JaamSim 2026-05, Job-Shop Alt A +WS1 [4,2,4,3,1] (AltA_WS1.cfg), Job-Shop Alt B +WS2 [3,3,4,3,1] (AltB_WS2.cfg), Job-Shop Alt C +WS4 [3,2,4,4,1] (AltC_WS4.cfg), Job-Shop Baseline [3,2,4,3,1] (Soal_10_4_JobShop_Baseline.cfg) (+30 more)

### Community 2 - "Word Report Builder"
Cohesion: 0.15
Nodes (25): add_bullet(), add_callout(), add_caption(), add_chapter(), add_code_block(), add_field(), add_figure(), add_formula() (+17 more)

### Community 3 - "Final Report Charts & GUIs"
Cohesion: 0.07
Nodes (36): grafik_soal_10_2.png (Soal 10.2 JaamSim Results Chart), Soal 10.2(a)-(b): 90% Confidence Interval Plot (JaamSim), Soal 10.2(c): Dudewicz-Dalal Procedure Bar Chart (Best: Klunkytel), Klunkytel (M/M/2) Queueing System (N2=65, X_bar1=3.21, X_tilde=3.74 min), Law Example 10.1 Reference (zeta=0.43 min, Zippytel=4.13 min, Klunkytel=3.70 min), 10.2(a) Paired-t 90% CI (Est=1.57, CI=[-1.27, 4.42], n1=5, n2=5, df=4), 10.2(b) Welch-t 90% CI (Est=-0.37, CI=[-3.35, 2.61], n1=5, n2=10, df=9), Zippytel (M/M/1) Queueing System (N1=133, X_bar1=3.93, X_tilde=3.97 min) (+28 more)

### Community 4 - "Obsidian Documentation & Audit"
Cohesion: 0.09
Nodes (24): 00 Atlas — Documentation Index (Law 10.2 & 10.4), Graphify Knowledge Graph Artifacts (GRAPH_REPORT.md, graph.html, graph.json), Pipeline Orchestrators (build_sim_project_jaamsim/excels/reports/latex.py), 01 Arsitektur dan Pipeline Repo, Root Layer: Initial SimPy Prototype -> jalankan_jaamsim.py Consolidation, SIMULATION_PROJECT/ Final Separated Structure (SOAL_10_2, SOAL_10_4, FINAL_REPORT), Part (c) Dudewicz-Dalal Procedure (k=2, n0=20, d*=0.40, h1=1.896; Klunkytel 3.7411 vs Zippytel 3.9732), 02 Soal 10.2 - ATM Zippytel vs Klunkytel (+16 more)

### Community 5 - "Root Analysis Charts & CLI"
Cohesion: 0.08
Nodes (31): Soal 10.2 Comparison Chart (JaamSim), Dudewicz-Dalal Procedure 10.2(c) (Best: Klunkytel), Klunkytel M/M/2 Delay (N2=65, X_tilde=3.74 min), Law Ex. 10.1 Reference (zeta=0.43, 4.13 vs 3.70 min), Paired-t 90% CI (Est=1.57, [-1.27, 4.42]), Welch-t 90% CI (Est=-0.37, [-3.35, 2.61]), Zippytel M/M/1 Delay (N1=133, X_tilde=3.97 min), Existing System [3,2,4,3,1] Bottlenecks at WS1, WS2, WS4 (>90%) (+23 more)

### Community 6 - "Excel Summary & DD Formulas"
Cohesion: 0.12
Nodes (24): Dudewicz-Dalal Dynamic Excel Formulas (AVERAGE, VAR.S, STDEV.S, ROUNDUP, SQRT, INDEX/MATCH), Excel Formula Audit: Soal 10.4 Dudewicz-Dalal Table, Minimum Weighted Mean Selection Formula (INDEX/MATCH/MIN on L9:L11), Averill M. Law - Simulation Modeling and Analysis (pp. 603-604), Bar Chart: Overall Average Job Total Delay (DD JaamSim vs Law Sec. 2.7.3), JaamSim 2026-05 Discrete-Event Simulation Engine, Excel Ringkasan: Simulation Results & Statistical Analysis (Soal 10.2 & 10.4), Ringkasan Soal 10.2: Zippytel (M/M/1) vs Klunkytel (M/M/2) (+16 more)

### Community 7 - "Plot & Screenshot Generator"
Cohesion: 0.14
Nodes (11): export_excel_screenshots(), main(), make_charts(), render_simpy_terminal_screenshot(), trim_whitespace(), draw_arrow(), draw_box(), main() (+3 more)

### Community 8 - "Win32 GUI Screenshot Capture"
Cohesion: 0.20
Nodes (6): add_gui_enhancements(), capture_hwnd_printwindow(), capture_model_gui(), find_jaamsim_windows(), main(), set_dpi_aware()

### Community 9 - "Root Excel Workbook Builder"
Cohesion: 0.32
Nodes (10): add_banner(), add_section_header(), build_sheet_10_2_ab(), build_sheet_10_2_c(), build_sheet_10_4(), build_sheet_ringkasan(), configure_print(), main() (+2 more)

### Community 10 - "Project Excel Workbooks Builder"
Cohesion: 0.41
Nodes (11): add_banner(), add_sec(), build_dd_10_2_xlsx(), build_dd_10_4_xlsx(), build_paired_t_xlsx(), build_welch_t_xlsx(), main(), set_widths() (+3 more)

### Community 11 - "Soal 10.2 Excel & Params"
Cohesion: 0.19
Nodes (12): Soal_10_2_Zippytel.cfg, JaamSim GUI Layout: Soal 10.2 Zippytel (M/M/1), DD Parameters Soal 10.2(c) (k=2, n0=20, P*=0.90, d*=0.40 mnt, h1=1.896), Excel Sheet: Soal 10.2(c) Dudewicz-Dalal Zippytel vs Klunkytel, Klunkytel M/M/2 (1.8 mnt) DD Results, Law Example 10.1 Reference Validation, Zippytel M/M/1 (0.9 mnt) DD Results, Excel Sheet: Soal 10.2(a) Paired-t 90% Confidence Interval (+4 more)

### Community 12 - "Soal 10.4 Excel & Formulas"
Cohesion: 0.27
Nodes (11): Alt A: Tambah Mesin WS 1 [4, 2, 4, 3, 1], Alt B: Tambah Mesin WS 2 [3, 3, 4, 3, 1] (Best Recommendation), Alt C: Tambah Mesin WS 4 [3, 2, 4, 4, 1], Eksisting Baseline [3, 2, 4, 3, 1], DD Parameters Soal 10.4 (k=3, n0=20, P*=0.90, d*=1.00 h, h1=2.342, Warm-up 80h / Obs 720h), Excel Sheet: Soal 10.4 Dudewicz-Dalal Job-Shop 5 Stasiun Kerja, Excel Formulas View: Soal 10.4 DD Calculation Table, Pilot Statistics Formulas (AVERAGE, VAR.S, STDEV.S on Rows 22:41) (+3 more)

### Community 13 - "Soal 10.2 Methodological Notes"
Cohesion: 0.33
Nodes (6): Klunkytel M/M/2 Model (Capacity=2, Exp(1.8 min) Service, Benchmark 3.70 min), Part (a) Paired-t 90% CI (n=5, Z_bar=1.5745, CI=[-1.2717, 4.4207] min), Soal 10.2 1-Rep Validation (WaitQueue.NumberProcessed=100, 0 NaN), Part (b) Welch-t 90% CI (n1=5, n2=10, df=9, CI=[-3.3465, 2.6142] min), Zippytel M/M/1 Model (1 Server, Exp(0.9 min) Service, Benchmark 4.13 min), Welch-t df Rounding Difference (Rounded df=9 vs Continuous df=4.9288)

### Community 14 - "Zippytel JaamSim Components"
Cohesion: 0.29
Nodes (7): ArrivalDist Exp(1.0 min), ArrivalGen (EntityGenerator), Customer (SimEntity), Zippytel_Server (Server), ServiceDist Exp(0.9 min), Sink (EntitySink), WaitQueue (Queue)

### Community 15 - "Soal 10.4 Architecture & Estimator"
Cohesion: 0.50
Nodes (3): Baseline [3,2,4,3,1] (20 Rep: 12.4718 h; WS2 Heavy Bottleneck rho=99.0%), JaamSim Job-Shop Architecture (JobGen -> Router -> WS1..5 -> ExitBranch -> StatType1..3), Job-Shop 5-Workstation 2-Erlang Spec (Poisson 4 jobs/h, 80h Warm-up + 720h Obs)

## Knowledge Gaps
- **44 isolated node(s):** `JaamSim 2026-05 Simulation Engine`, `Graphify Knowledge Graph Artifacts (GRAPH_REPORT.md, graph.html, graph.json)`, `Part (a) Paired-t 90% CI (n=5, Z_bar=1.5745, CI=[-1.2717, 4.4207] min)`, `Baseline [3,2,4,3,1] (20 Rep: 12.4718 h; WS2 Heavy Bottleneck rho=99.0%)`, `Alt A: +1 Machine WS1 [4,2,4,3,1] (N=186, X_tilde=10.3555 h)` (+39 more)
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 90 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `JaamSim 2026-05` connect `Combined Report & DD Models` to `JaamSim & LaTeX Pipeline`?**
  _High betweenness centrality (0.096) - this node is a cross-community bridge._
- **What connects `JaamSim 2026-05 Simulation Engine`, `Graphify Knowledge Graph Artifacts (GRAPH_REPORT.md, graph.html, graph.json)`, `Part (a) Paired-t 90% CI (n=5, Z_bar=1.5745, CI=[-1.2717, 4.4207] min)` to the rest of the system?**
  _44 weakly-connected nodes found - possible documentation gaps or missing edges._
- **Should `JaamSim & LaTeX Pipeline` be split into smaller, more focused modules?**
  _Cohesion score 0.08200290275761973 - nodes in this community are weakly interconnected._
- **Should `Combined Report & DD Models` be split into smaller, more focused modules?**
  _Cohesion score 0.06463414634146342 - nodes in this community are weakly interconnected._
- **Should `Word Report Builder` be split into smaller, more focused modules?**
  _Cohesion score 0.14935988620199148 - nodes in this community are weakly interconnected._
- **Should `Final Report Charts & GUIs` be split into smaller, more focused modules?**
  _Cohesion score 0.06666666666666667 - nodes in this community are weakly interconnected._
- **Should `Obsidian Documentation & Audit` be split into smaller, more focused modules?**
  _Cohesion score 0.08870967741935484 - nodes in this community are weakly interconnected._