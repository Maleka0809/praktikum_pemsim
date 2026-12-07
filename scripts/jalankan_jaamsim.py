"""
Membangun dan menjalankan seluruh model JaamSim (.cfg) untuk:
- Soal 10.2: Zippytel (M/M/1) & Klunkytel (M/M/2) -> Bagian (a), (b), (c) Prosedur DD
- Soal 10.4: Job-Shop 5 Stasiun Kerja (Law Sec. 2.7) -> Validasi Baseline & 3 Alternatif Prosedur DD

Seluruh replikasi dijalankan secara autentik oleh JaamSim2026-05.exe (-h),
data .dat diparsing, dan hasil lengkap disimpan ke hasil_simulasi.json.
"""

import json
import math
import os
import shutil
import subprocess
import time
from pathlib import Path
from scipy import stats


def _resolve_jaamsim_exe() -> str:
    if os.name == "nt":
        return r"C:\Users\Maleka Ghaniya\Downloads\JaamSim2026-05.exe"
    return (
        shutil.which("jaamsim-2026-05")
        or shutil.which("jaamsim")
        or str(Path.home() / ".local" / "bin" / "jaamsim-2026-05")
    )


JAAMSIM_EXE = _resolve_jaamsim_exe()
BASE_DIR = Path(__file__).resolve().parent.parent
MODEL_DIR = BASE_DIR / "archive" / "jaamsim_models"


def sample_stats(data):
    n = len(data)
    mean = sum(data) / n
    var = sum((x - mean) ** 2 for x in data) / (n - 1) if n > 1 else 0.0
    return mean, var, math.sqrt(var)


def run_jaamsim_cfg(cfg_path: Path):
    """Menjalankan JaamSim headless (-h) pada file .cfg dan mem-parsing file .dat hasilnya."""
    dat_path = cfg_path.with_suffix(".dat")
    log_path = cfg_path.with_suffix(".log")
    for f in (dat_path, log_path):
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
    lines = dat_path.read_text(encoding="utf-8", errors="replace").splitlines()
    for line in lines[1:]:
        parts = line.split("\t")
        if len(parts) < 3:
            continue
        # Baris ringkasan akhir memiliki kolom Replication kosong
        if parts[0].strip() == "" or parts[1].strip() == "":
            continue
        # Nilai output berada di kolom 2, 4, 6, ... (JaamSim memisahkan tiap output dengan tab kosong utk error)
        vals = []
        for tok in parts[2:]:
            tok = tok.strip()
            if tok != "":
                vals.append(float(tok))
        rows.append(vals)
    return rows


# ==============================================================================
# GENERATOR FILE .CFG JAAMSIM — SOAL 10.2 (ZIPPYTEL & KLUNKYTEL)
# ==============================================================================

def make_zippytel_cfg(num_reps: int, seed_offset: int, base_seed: int = 101) -> str:
    return f"""RecordEdits

Define ExponentialDistribution {{ ArrivalDist ServiceDist }}
Define SimEntity {{ Customer }}
Define EntityGenerator {{ ArrivalGen }}
Define Queue {{ WaitQueue }}
Define Server {{ Zippytel_Server }}
Define EntitySink {{ Sink }}
Define DisplayEntity {{ XY-Grid XYZ-Axis }}
Define OverlayClock {{ Clock }}
Define OverlayText {{ Title KPIBox }}
Define View {{ View1 }}

# --- Pengaturan Simulasi ---
Simulation Description {{ 'Soal 10.2: Sistem Zippytel (M/M/1) - Law Example 10.1' }}
Simulation RunDuration {{ 100000 min }}
Simulation NumberOfReplications {{ {num_reps} }}
Simulation GlobalSubstreamSeed {{ '[Simulation].ReplicationNumber + {seed_offset}' }}
Simulation PrintReport {{ FALSE }}

# --- Distribusi Acak ---
ArrivalDist UnitType {{ TimeUnit }}
ArrivalDist RandomSeed {{ {base_seed} }}
ArrivalDist Mean {{ 1.0 min }}
ArrivalDist Position {{ -5.5 2.0 0.0 m }}

ServiceDist UnitType {{ TimeUnit }}
ServiceDist RandomSeed {{ {base_seed + 1} }}
ServiceDist Mean {{ 0.9 min }}
ServiceDist Position {{ 1.5 2.0 0.0 m }}

# --- Alur Proses Antrean M/M/1 (100 Pelanggan Pertama) ---
Customer Position {{ -8.0 0.0 0.0 m }}

ArrivalGen PrototypeEntity {{ Customer }}
ArrivalGen FirstArrivalTime {{ ArrivalDist }}
ArrivalGen InterArrivalTime {{ ArrivalDist }}
ArrivalGen MaxNumber {{ 100 }}
ArrivalGen NextComponent {{ WaitQueue }}
ArrivalGen Position {{ -5.5 0.0 0.0 m }}

WaitQueue Position {{ -2.0 0.0 0.0 m }}

Zippytel_Server WaitQueue {{ WaitQueue }}
Zippytel_Server ServiceTime {{ ServiceDist }}
Zippytel_Server NextComponent {{ Sink }}
Zippytel_Server Position {{ 1.5 0.0 0.0 m }}

Sink Position {{ 5.0 0.0 0.0 m }}

# --- Tampilan Visual GUI ---
XY-Grid Show {{ FALSE }}
XYZ-Axis Show {{ FALSE }}

Clock Description {{ 'Simulation date and time' }}
Clock ScreenPosition {{ 15 15 }}
Clock AlignBottom {{ TRUE }}
Clock TextHeight {{ 10 }}
Clock DateFormat {{ 'yyyy-MMM-dd HH:mm:ss' }}

Title Format {{ 'SOAL 10.2: SISTEM ZIPPYTEL (M/M/1) - Arrival Exp(1.0 min), Service Exp(0.9 min), 100 Pelanggan' }}
Title ScreenPosition {{ 15 15 }}
Title TextHeight {{ 16 }}
Title FontColour {{ 15 76 129 }}
Title FontStyle {{ BOLD }}

KPIBox Format {{ 'Rata-rata Delay Antrean d_Z(100): %.4f menit' }}
KPIBox DataSource {{ '[WaitQueue].AverageQueueTime / 1[min]' }}
KPIBox ScreenPosition {{ 15 45 }}
KPIBox TextHeight {{ 14 }}
KPIBox FontColour {{ 15 81 50 }}
KPIBox FontStyle {{ BOLD }}

View1 Description {{ 'Default view window' }}
View1 ViewCenter {{ -1.0 0.8 0.0 m }}
View1 ViewPosition {{ -1.0 0.8 18.0 m }}
View1 ShowWindow {{ TRUE }}
View1 Lock2D {{ TRUE }}

# --- Output Replikasi (.dat) ---
Simulation RunOutputList {{ {{ '[WaitQueue].AverageQueueTime / 1[min]' }} {{ '[WaitQueue].NumberProcessed' }} }}
"""


def make_klunkytel_cfg(num_reps: int, seed_offset: int, base_seed: int = 201) -> str:
    return f"""RecordEdits

Define ExponentialDistribution {{ ArrivalDist ServiceDist }}
Define Resource {{ Klunkytel_Servers }}
Define SimEntity {{ Customer }}
Define EntityGenerator {{ ArrivalGen }}
Define Queue {{ WaitQueue }}
Define Seize {{ Seize_Server }}
Define EntityDelay {{ Service_Delay }}
Define Release {{ Release_Server }}
Define EntitySink {{ Sink }}
Define DisplayEntity {{ XY-Grid XYZ-Axis }}
Define OverlayClock {{ Clock }}
Define OverlayText {{ Title KPIBox }}
Define View {{ View1 }}

# --- Pengaturan Simulasi ---
Simulation Description {{ 'Soal 10.2: Sistem Klunkytel (M/M/2) - Law Example 10.1' }}
Simulation RunDuration {{ 100000 min }}
Simulation NumberOfReplications {{ {num_reps} }}
Simulation GlobalSubstreamSeed {{ '[Simulation].ReplicationNumber + {seed_offset}' }}
Simulation PrintReport {{ FALSE }}

# --- Distribusi & Resource (2 Server Paralel) ---
ArrivalDist UnitType {{ TimeUnit }}
ArrivalDist RandomSeed {{ {base_seed} }}
ArrivalDist Mean {{ 1.0 min }}
ArrivalDist Position {{ -6.5 2.2 0.0 m }}

ServiceDist UnitType {{ TimeUnit }}
ServiceDist RandomSeed {{ {base_seed + 1} }}
ServiceDist Mean {{ 1.8 min }}
ServiceDist Position {{ 1.5 2.2 0.0 m }}

Klunkytel_Servers Capacity {{ 2 }}
Klunkytel_Servers Position {{ -1.0 2.2 0.0 m }}

# --- Alur Proses Antrean M/M/2 (100 Pelanggan Pertama) ---
Customer Position {{ -9.0 0.0 0.0 m }}

ArrivalGen PrototypeEntity {{ Customer }}
ArrivalGen FirstArrivalTime {{ ArrivalDist }}
ArrivalGen InterArrivalTime {{ ArrivalDist }}
ArrivalGen MaxNumber {{ 100 }}
ArrivalGen NextComponent {{ WaitQueue }}
ArrivalGen Position {{ -6.5 0.0 0.0 m }}

WaitQueue Position {{ -3.8 0.0 0.0 m }}

Seize_Server WaitQueue {{ WaitQueue }}
Seize_Server ResourceList {{ Klunkytel_Servers }}
Seize_Server NextComponent {{ Service_Delay }}
Seize_Server Position {{ -1.0 0.0 0.0 m }}

Service_Delay Duration {{ ServiceDist }}
Service_Delay NextComponent {{ Release_Server }}
Service_Delay Position {{ 1.5 0.0 0.0 m }}

Release_Server ResourceList {{ Klunkytel_Servers }}
Release_Server NextComponent {{ Sink }}
Release_Server Position {{ 4.2 0.0 0.0 m }}

Sink Position {{ 6.8 0.0 0.0 m }}

# --- Tampilan Visual GUI ---
XY-Grid Show {{ FALSE }}
XYZ-Axis Show {{ FALSE }}

Clock Description {{ 'Simulation date and time' }}
Clock ScreenPosition {{ 15 15 }}
Clock AlignBottom {{ TRUE }}
Clock TextHeight {{ 10 }}
Clock DateFormat {{ 'yyyy-MMM-dd HH:mm:ss' }}

Title Format {{ 'SOAL 10.2: SISTEM KLUNKYTEL (M/M/2) - 2 Server, Arrival Exp(1.0 min), Service Exp(1.8 min), 100 Pelanggan' }}
Title ScreenPosition {{ 15 15 }}
Title TextHeight {{ 15 }}
Title FontColour {{ 15 76 129 }}
Title FontStyle {{ BOLD }}

KPIBox Format {{ 'Rata-rata Delay Antrean d_K(100): %.4f menit' }}
KPIBox DataSource {{ '[WaitQueue].AverageQueueTime / 1[min]' }}
KPIBox ScreenPosition {{ 15 45 }}
KPIBox TextHeight {{ 14 }}
KPIBox FontColour {{ 15 81 50 }}
KPIBox FontStyle {{ BOLD }}

View1 Description {{ 'Default view window' }}
View1 ViewCenter {{ -0.8 0.8 0.0 m }}
View1 ViewPosition {{ -0.8 0.8 21.0 m }}
View1 ShowWindow {{ TRUE }}
View1 Lock2D {{ TRUE }}

# --- Output Replikasi (.dat) ---
Simulation RunOutputList {{ {{ '[WaitQueue].AverageQueueTime / 1[min]' }} {{ '[WaitQueue].NumberProcessed' }} }}
"""


# ==============================================================================
# GENERATOR FILE .CFG JAAMSIM — SOAL 10.4 (JOB-SHOP 5 STASIUN KERJA)
# ==============================================================================

def make_jobshop_cfg(title_label: str, machines: list, num_reps: int, seed_offset: int, base_seed: int) -> str:
    m1, m2, m3, m4, m5 = machines
    m_str = f"[{m1}, {m2}, {m3}, {m4}, {m5}]"
    return f"""RecordEdits

Define ExponentialDistribution {{ ArrDist }}
Define DiscreteDistribution {{ JobTypeDist }}
Define GammaDistribution {{ E2_050 E2_060 E2_085 E2_110 E2_080 E2_075 E2_120 E2_025 E2_070 E2_090 E2_100 }}
Define Resource {{ ResWS1 ResWS2 ResWS3 ResWS4 ResWS5 }}
Define SimEntity {{ Job }}
Define EntityGenerator {{ JobGen }}
Define Assign {{ SetJobType Enter_WS1 Enter_WS2 Enter_WS3 Enter_WS4 Enter_WS5 Start_WS1 Start_WS2 Start_WS3 Start_WS4 Start_WS5 }}
Define Queue {{ Q_WS1 Q_WS2 Q_WS3 Q_WS4 Q_WS5 }}
Define Seize {{ Seize_WS1 Seize_WS2 Seize_WS3 Seize_WS4 Seize_WS5 }}
Define EntityDelay {{ Srv_WS1 Srv_WS2 Srv_WS3 Srv_WS4 Srv_WS5 }}
Define Release {{ Rel_WS1 Rel_WS2 Rel_WS3 Rel_WS4 Rel_WS5 }}
Define Branch {{ Router ExitBranch }}
Define Statistics {{ StatType1 StatType2 StatType3 }}
Define EntitySink {{ Sink }}
Define DisplayEntity {{ XY-Grid XYZ-Axis }}
Define OverlayClock {{ Clock }}
Define OverlayText {{ Title KPIBox UtilBox }}
Define View {{ View1 }}

# --- Pengaturan Simulasi (Warm-up 10 hari = 80 jam, Pengamatan 90 hari = 720 jam) ---
Simulation Description {{ 'Soal 10.4 Job-Shop {title_label} {m_str}' }}
Simulation InitializationDuration {{ 80 h }}
Simulation RunDuration {{ 720 h }}
Simulation NumberOfReplications {{ {num_reps} }}
Simulation GlobalSubstreamSeed {{ '[Simulation].ReplicationNumber + {seed_offset}' }}
Simulation PrintReport {{ FALSE }}

# --- Atribut Job ---
Job AttributeDefinitionList {{ {{ JobType 1 }} {{ Step 1 }} {{ EnterQ 0[h] }} {{ TotalDelay 0[h] }} }}
Job Position {{ -13.0 0.0 0.0 m }}

# --- Distribusi Kedatangan & Tipe Job ---
ArrDist UnitType {{ TimeUnit }}
ArrDist RandomSeed {{ {base_seed} }}
ArrDist Mean {{ 0.25 h }}
ArrDist Position {{ -11.0 4.5 0.0 m }}

JobTypeDist UnitType {{ DimensionlessUnit }}
JobTypeDist RandomSeed {{ {base_seed + 1} }}
JobTypeDist ValueList {{ 1 2 3 }}
JobTypeDist ProbabilityList {{ 0.30 0.50 0.20 }}
JobTypeDist Position {{ -8.5 4.5 0.0 m }}

# --- Distribusi Waktu Pelayanan 2-Erlang (Gamma Shape=2) ---
E2_050 UnitType {{ TimeUnit }}
E2_050 RandomSeed {{ {base_seed + 11} }}
E2_050 Mean {{ 0.50 h }}
E2_050 Shape {{ 2 }}
E2_050 Position {{ -5.5 6.5 0.0 m }}

E2_060 UnitType {{ TimeUnit }}
E2_060 RandomSeed {{ {base_seed + 12} }}
E2_060 Mean {{ 0.60 h }}
E2_060 Shape {{ 2 }}
E2_060 Position {{ -3.8 6.5 0.0 m }}

E2_085 UnitType {{ TimeUnit }}
E2_085 RandomSeed {{ {base_seed + 13} }}
E2_085 Mean {{ 0.85 h }}
E2_085 Shape {{ 2 }}
E2_085 Position {{ -2.1 6.5 0.0 m }}

E2_110 UnitType {{ TimeUnit }}
E2_110 RandomSeed {{ {base_seed + 14} }}
E2_110 Mean {{ 1.10 h }}
E2_110 Shape {{ 2 }}
E2_110 Position {{ -0.4 6.5 0.0 m }}

E2_080 UnitType {{ TimeUnit }}
E2_080 RandomSeed {{ {base_seed + 15} }}
E2_080 Mean {{ 0.80 h }}
E2_080 Shape {{ 2 }}
E2_080 Position {{ 1.3 6.5 0.0 m }}

E2_075 UnitType {{ TimeUnit }}
E2_075 RandomSeed {{ {base_seed + 16} }}
E2_075 Mean {{ 0.75 h }}
E2_075 Shape {{ 2 }}
E2_075 Position {{ 3.0 6.5 0.0 m }}

E2_120 UnitType {{ TimeUnit }}
E2_120 RandomSeed {{ {base_seed + 17} }}
E2_120 Mean {{ 1.20 h }}
E2_120 Shape {{ 2 }}
E2_120 Position {{ 4.7 6.5 0.0 m }}

E2_025 UnitType {{ TimeUnit }}
E2_025 RandomSeed {{ {base_seed + 18} }}
E2_025 Mean {{ 0.25 h }}
E2_025 Shape {{ 2 }}
E2_025 Position {{ 6.4 6.5 0.0 m }}

E2_070 UnitType {{ TimeUnit }}
E2_070 RandomSeed {{ {base_seed + 19} }}
E2_070 Mean {{ 0.70 h }}
E2_070 Shape {{ 2 }}
E2_070 Position {{ 8.1 6.5 0.0 m }}

E2_090 UnitType {{ TimeUnit }}
E2_090 RandomSeed {{ {base_seed + 20} }}
E2_090 Mean {{ 0.90 h }}
E2_090 Shape {{ 2 }}
E2_090 Position {{ 9.8 6.5 0.0 m }}

E2_100 UnitType {{ TimeUnit }}
E2_100 RandomSeed {{ {base_seed + 21} }}
E2_100 Mean {{ 1.00 h }}
E2_100 Shape {{ 2 }}
E2_100 Position {{ 11.5 6.5 0.0 m }}

# --- Kapasitas Mesin 5 Stasiun Kerja ---
ResWS1 Capacity {{ {m1} }}
ResWS1 Position {{ 0.0 4.6 0.0 m }}

ResWS2 Capacity {{ {m2} }}
ResWS2 Position {{ 0.0 2.6 0.0 m }}

ResWS3 Capacity {{ {m3} }}
ResWS3 Position {{ 0.0 0.6 0.0 m }}

ResWS4 Capacity {{ {m4} }}
ResWS4 Position {{ 0.0 -1.4 0.0 m }}

ResWS5 Capacity {{ {m5} }}
ResWS5 Position {{ 0.0 -3.4 0.0 m }}

# --- Kedatangan & Routing Pusat ---
JobGen PrototypeEntity {{ Job }}
JobGen FirstArrivalTime {{ ArrDist }}
JobGen InterArrivalTime {{ ArrDist }}
JobGen NextComponent {{ SetJobType }}
JobGen Position {{ -11.0 0.0 0.0 m }}

SetJobType AttributeAssignmentList {{ {{ 'this.obj.JobType = [JobTypeDist].Value' }} {{ 'this.obj.Step = 1' }} {{ 'this.obj.TotalDelay = 0[h]' }} }}
SetJobType NextComponent {{ Router }}
SetJobType Position {{ -8.5 0.0 0.0 m }}

Router NextComponentList {{ Enter_WS1 Enter_WS2 Enter_WS3 Enter_WS4 Enter_WS5 ExitBranch }}
Router Choice {{ 'this.obj.JobType == 1 ? (this.obj.Step == 1 ? 3 : this.obj.Step == 2 ? 1 : this.obj.Step == 3 ? 2 : this.obj.Step == 4 ? 5 : 6) : (this.obj.JobType == 2 ? (this.obj.Step == 1 ? 4 : this.obj.Step == 2 ? 1 : this.obj.Step == 3 ? 3 : 6) : (this.obj.Step == 1 ? 2 : this.obj.Step == 2 ? 5 : this.obj.Step == 3 ? 1 : this.obj.Step == 4 ? 4 : this.obj.Step == 5 ? 3 : 6))' }}
Router Position {{ -6.0 0.0 0.0 m }}

# --- Stasiun Kerja 1 ---
Enter_WS1 AttributeAssignmentList {{ {{ 'this.obj.EnterQ = [Simulation].SimTime' }} }}
Enter_WS1 NextComponent {{ Q_WS1 }}
Enter_WS1 Position {{ -3.2 4.0 0.0 m }}
Q_WS1 Position {{ -1.6 4.0 0.0 m }}
Seize_WS1 WaitQueue {{ Q_WS1 }}
Seize_WS1 ResourceList {{ ResWS1 }}
Seize_WS1 NextComponent {{ Start_WS1 }}
Seize_WS1 Position {{ 0.0 4.0 0.0 m }}
Start_WS1 AttributeAssignmentList {{ {{ 'this.obj.TotalDelay = this.obj.TotalDelay + [Simulation].SimTime - this.obj.EnterQ' }} {{ 'this.obj.Step = this.obj.Step + 1' }} }}
Start_WS1 NextComponent {{ Srv_WS1 }}
Start_WS1 Position {{ 1.6 4.0 0.0 m }}
Srv_WS1 Duration {{ 'this.obj.JobType == 1 ? [E2_060].Value : (this.obj.JobType == 2 ? [E2_080].Value : [E2_070].Value)' }}
Srv_WS1 NextComponent {{ Rel_WS1 }}
Srv_WS1 Position {{ 3.2 4.0 0.0 m }}
Rel_WS1 ResourceList {{ ResWS1 }}
Rel_WS1 NextComponent {{ Router }}
Rel_WS1 Position {{ 4.8 4.0 0.0 m }}

# --- Stasiun Kerja 2 ---
Enter_WS2 AttributeAssignmentList {{ {{ 'this.obj.EnterQ = [Simulation].SimTime' }} }}
Enter_WS2 NextComponent {{ Q_WS2 }}
Enter_WS2 Position {{ -3.2 2.0 0.0 m }}
Q_WS2 Position {{ -1.6 2.0 0.0 m }}
Seize_WS2 WaitQueue {{ Q_WS2 }}
Seize_WS2 ResourceList {{ ResWS2 }}
Seize_WS2 NextComponent {{ Start_WS2 }}
Seize_WS2 Position {{ 0.0 2.0 0.0 m }}
Start_WS2 AttributeAssignmentList {{ {{ 'this.obj.TotalDelay = this.obj.TotalDelay + [Simulation].SimTime - this.obj.EnterQ' }} {{ 'this.obj.Step = this.obj.Step + 1' }} }}
Start_WS2 NextComponent {{ Srv_WS2 }}
Start_WS2 Position {{ 1.6 2.0 0.0 m }}
Srv_WS2 Duration {{ 'this.obj.JobType == 1 ? [E2_085].Value : [E2_120].Value' }}
Srv_WS2 NextComponent {{ Rel_WS2 }}
Srv_WS2 Position {{ 3.2 2.0 0.0 m }}
Rel_WS2 ResourceList {{ ResWS2 }}
Rel_WS2 NextComponent {{ Router }}
Rel_WS2 Position {{ 4.8 2.0 0.0 m }}

# --- Stasiun Kerja 3 ---
Enter_WS3 AttributeAssignmentList {{ {{ 'this.obj.EnterQ = [Simulation].SimTime' }} }}
Enter_WS3 NextComponent {{ Q_WS3 }}
Enter_WS3 Position {{ -3.2 0.0 0.0 m }}
Q_WS3 Position {{ -1.6 0.0 0.0 m }}
Seize_WS3 WaitQueue {{ Q_WS3 }}
Seize_WS3 ResourceList {{ ResWS3 }}
Seize_WS3 NextComponent {{ Start_WS3 }}
Seize_WS3 Position {{ 0.0 0.0 0.0 m }}
Start_WS3 AttributeAssignmentList {{ {{ 'this.obj.TotalDelay = this.obj.TotalDelay + [Simulation].SimTime - this.obj.EnterQ' }} {{ 'this.obj.Step = this.obj.Step + 1' }} }}
Start_WS3 NextComponent {{ Srv_WS3 }}
Start_WS3 Position {{ 1.6 0.0 0.0 m }}
Srv_WS3 Duration {{ 'this.obj.JobType == 1 ? [E2_050].Value : (this.obj.JobType == 2 ? [E2_075].Value : [E2_100].Value)' }}
Srv_WS3 NextComponent {{ Rel_WS3 }}
Srv_WS3 Position {{ 3.2 0.0 0.0 m }}
Rel_WS3 ResourceList {{ ResWS3 }}
Rel_WS3 NextComponent {{ Router }}
Rel_WS3 Position {{ 4.8 0.0 0.0 m }}

# --- Stasiun Kerja 4 ---
Enter_WS4 AttributeAssignmentList {{ {{ 'this.obj.EnterQ = [Simulation].SimTime' }} }}
Enter_WS4 NextComponent {{ Q_WS4 }}
Enter_WS4 Position {{ -3.2 -2.0 0.0 m }}
Q_WS4 Position {{ -1.6 -2.0 0.0 m }}
Seize_WS4 WaitQueue {{ Q_WS4 }}
Seize_WS4 ResourceList {{ ResWS4 }}
Seize_WS4 NextComponent {{ Start_WS4 }}
Seize_WS4 Position {{ 0.0 -2.0 0.0 m }}
Start_WS4 AttributeAssignmentList {{ {{ 'this.obj.TotalDelay = this.obj.TotalDelay + [Simulation].SimTime - this.obj.EnterQ' }} {{ 'this.obj.Step = this.obj.Step + 1' }} }}
Start_WS4 NextComponent {{ Srv_WS4 }}
Start_WS4 Position {{ 1.6 -2.0 0.0 m }}
Srv_WS4 Duration {{ 'this.obj.JobType == 2 ? [E2_110].Value : [E2_090].Value' }}
Srv_WS4 NextComponent {{ Rel_WS4 }}
Srv_WS4 Position {{ 3.2 -2.0 0.0 m }}
Rel_WS4 ResourceList {{ ResWS4 }}
Rel_WS4 NextComponent {{ Router }}
Rel_WS4 Position {{ 4.8 -2.0 0.0 m }}

# --- Stasiun Kerja 5 ---
Enter_WS5 AttributeAssignmentList {{ {{ 'this.obj.EnterQ = [Simulation].SimTime' }} }}
Enter_WS5 NextComponent {{ Q_WS5 }}
Enter_WS5 Position {{ -3.2 -4.0 0.0 m }}
Q_WS5 Position {{ -1.6 -4.0 0.0 m }}
Seize_WS5 WaitQueue {{ Q_WS5 }}
Seize_WS5 ResourceList {{ ResWS5 }}
Seize_WS5 NextComponent {{ Start_WS5 }}
Seize_WS5 Position {{ 0.0 -4.0 0.0 m }}
Start_WS5 AttributeAssignmentList {{ {{ 'this.obj.TotalDelay = this.obj.TotalDelay + [Simulation].SimTime - this.obj.EnterQ' }} {{ 'this.obj.Step = this.obj.Step + 1' }} }}
Start_WS5 NextComponent {{ Srv_WS5 }}
Start_WS5 Position {{ 1.6 -4.0 0.0 m }}
Srv_WS5 Duration {{ 'this.obj.JobType == 1 ? [E2_050].Value : [E2_025].Value' }}
Srv_WS5 NextComponent {{ Rel_WS5 }}
Srv_WS5 Position {{ 3.2 -4.0 0.0 m }}
Rel_WS5 ResourceList {{ ResWS5 }}
Rel_WS5 NextComponent {{ Router }}
Rel_WS5 Position {{ 4.8 -4.0 0.0 m }}

# --- Statistik Per Tipe Job & Exit ---
ExitBranch NextComponentList {{ StatType1 StatType2 StatType3 }}
ExitBranch Choice {{ 'this.obj.JobType' }}
ExitBranch Position {{ 7.5 0.0 0.0 m }}

StatType1 UnitType {{ TimeUnit }}
StatType1 SampleValue {{ 'this.obj.TotalDelay' }}
StatType1 NextComponent {{ Sink }}
StatType1 Position {{ 9.8 2.0 0.0 m }}

StatType2 UnitType {{ TimeUnit }}
StatType2 SampleValue {{ 'this.obj.TotalDelay' }}
StatType2 NextComponent {{ Sink }}
StatType2 Position {{ 9.8 0.0 0.0 m }}

StatType3 UnitType {{ TimeUnit }}
StatType3 SampleValue {{ 'this.obj.TotalDelay' }}
StatType3 NextComponent {{ Sink }}
StatType3 Position {{ 9.8 -2.0 0.0 m }}

Sink Position {{ 12.2 0.0 0.0 m }}

# --- Tampilan Visual GUI ---
XY-Grid Show {{ FALSE }}
XYZ-Axis Show {{ FALSE }}

Clock Description {{ 'Simulation date and time' }}
Clock ScreenPosition {{ 15 15 }}
Clock AlignBottom {{ TRUE }}
Clock TextHeight {{ 10 }}
Clock DateFormat {{ 'yyyy-MMM-dd HH:mm:ss' }}

Title Format {{ 'SOAL 10.4: JOB-SHOP MODEL (LAW SEC. 2.7) - {title_label} {m_str} | Warm-up 80 jam, Obs 720 jam' }}
Title ScreenPosition {{ 15 15 }}
Title TextHeight {{ 15 }}
Title FontColour {{ 15 76 129 }}
Title FontStyle {{ BOLD }}

KPIBox Format {{ 'Overall Average Job Total Delay: %.4f jam' }}
KPIBox DataSource {{ '0.30*[StatType1].SampleAverage/1[h] + 0.50*[StatType2].SampleAverage/1[h] + 0.20*[StatType3].SampleAverage/1[h]' }}
KPIBox ScreenPosition {{ 15 42 }}
KPIBox TextHeight {{ 13 }}
KPIBox FontColour {{ 15 81 50 }}
KPIBox FontStyle {{ BOLD }}

UtilBox Format {{ 'Utilisasi WS2: %.1f%%' }}
UtilBox DataSource {{ '100*[ResWS2].UnitsInUseAverage/[ResWS2].Capacity' }}
UtilBox ScreenPosition {{ 15 66 }}
UtilBox TextHeight {{ 12 }}
UtilBox FontColour {{ 51 65 85 }}

View1 Description {{ 'Default view window' }}
View1 ViewCenter {{ 0.2 0.8 0.0 m }}
View1 ViewPosition {{ 0.2 0.8 30.0 m }}
View1 ShowWindow {{ TRUE }}
View1 Lock2D {{ TRUE }}

# --- Output Replikasi (.dat) ---
Simulation RunOutputList {{ {{ '0.30*[StatType1].SampleAverage/1[h] + 0.50*[StatType2].SampleAverage/1[h] + 0.20*[StatType3].SampleAverage/1[h]' }} {{ '[ResWS1].UnitsInUseAverage / [ResWS1].Capacity' }} {{ '[ResWS2].UnitsInUseAverage / [ResWS2].Capacity' }} {{ '[ResWS3].UnitsInUseAverage / [ResWS3].Capacity' }} {{ '[ResWS4].UnitsInUseAverage / [ResWS4].Capacity' }} {{ '[ResWS5].UnitsInUseAverage / [ResWS5].Capacity' }} }}
"""


# ==============================================================================
# EKSEKUSI SELURUH EKSPERIMEN JAAMSIM
# ==============================================================================

def main():
    t0 = time.time()
    print("=" * 80)
    print("EKSEKUSI SIMULASI KEJADIAN DISKRIT MENGGUNAKAN JAAMSIM 2026-05")
    print("=" * 80)

    # Hapus file _test sementara jika ada
    for f in MODEL_DIR.glob("_test_*"):
        f.unlink()

    # ------------------------------------------------------------------
    # SOAL 10.2(a): Paired-t 90% CI (n1 = n2 = 5, independen)
    # ------------------------------------------------------------------
    cfg_z_a = MODEL_DIR / "_run_10_2a_zippytel.cfg"
    cfg_k_a = MODEL_DIR / "_run_10_2a_klunkytel.cfg"
    cfg_z_a.write_text(make_zippytel_cfg(5, seed_offset=100, base_seed=101), encoding="ascii")
    cfg_k_a.write_text(make_klunkytel_cfg(5, seed_offset=200, base_seed=201), encoding="ascii")

    x1_a = [row[0] for row in run_jaamsim_cfg(cfg_z_a)]
    x2_a = [row[0] for row in run_jaamsim_cfg(cfg_k_a)]
    z_a = [a - b for a, b in zip(x1_a, x2_a)]
    z_bar_a, s2_z_a, s_z_a = sample_stats(z_a)
    df_a = 4
    t_crit_a = float(stats.t.ppf(0.95, df=df_a))
    se_a = math.sqrt(s2_z_a / 5)
    hw_a = t_crit_a * se_a
    ci_a = [z_bar_a - hw_a, z_bar_a + hw_a]

    print("\n--- 10.2(a) Paired-t 90% CI (JaamSim, n1 = n2 = 5) ---")
    for i in range(5):
        print(f"  Rep {i+1}: Zippytel={x1_a[i]:.6f}, Klunkytel={x2_a[i]:.6f}, Z={z_a[i]:+.6f}")
    print(f"  Z_bar={z_bar_a:.6f}, S_Z^2={s2_z_a:.6f}, HW={hw_a:.6f}, 90% CI=[{ci_a[0]:.6f}, {ci_a[1]:.6f}]")

    # ------------------------------------------------------------------
    # SOAL 10.2(b): Welch-t 90% CI (n1 = 5, n2 = 10, independen)
    # ------------------------------------------------------------------
    cfg_z_b = MODEL_DIR / "_run_10_2b_zippytel.cfg"
    cfg_k_b = MODEL_DIR / "_run_10_2b_klunkytel.cfg"
    cfg_z_b.write_text(make_zippytel_cfg(5, seed_offset=300, base_seed=111), encoding="ascii")
    cfg_k_b.write_text(make_klunkytel_cfg(10, seed_offset=400, base_seed=211), encoding="ascii")

    x1_b = [row[0] for row in run_jaamsim_cfg(cfg_z_b)]
    x2_b = [row[0] for row in run_jaamsim_cfg(cfg_k_b)]
    m1_b, v1_b, sd1_b = sample_stats(x1_b)
    m2_b, v2_b, sd2_b = sample_stats(x2_b)
    f_hat_exact = ((v1_b / 5 + v2_b / 10) ** 2) / (((v1_b / 5) ** 2) / 4 + ((v2_b / 10) ** 2) / 9)
    df_b = int(round(f_hat_exact))
    t_crit_b = float(stats.t.ppf(0.95, df=df_b))
    diff_b = m1_b - m2_b
    se_b = math.sqrt(v1_b / 5 + v2_b / 10)
    hw_b = t_crit_b * se_b
    ci_b = [diff_b - hw_b, diff_b + hw_b]

    print("\n--- 10.2(b) Welch-t 90% CI (JaamSim, n1 = 5, n2 = 10) ---")
    print(f"  Zippytel : X1_bar={m1_b:.6f}, S1^2={v1_b:.6f}")
    print(f"  Klunkytel: X2_bar={m2_b:.6f}, S2^2={v2_b:.6f}")
    print(f"  diff={diff_b:.6f}, f_hat={f_hat_exact:.6f} -> df={df_b}, HW={hw_b:.6f}, 90% CI=[{ci_b[0]:.6f}, {ci_b[1]:.6f}]")

    # ------------------------------------------------------------------
    # SOAL 10.2(c): Prosedur Dudewicz-Dalal (k=2, n0=20, P*=0.90, d*=0.4, h1=1.896)
    # ------------------------------------------------------------------
    n0 = 20
    d_star_2 = 0.4
    h1_2 = 1.896
    dd_10_2 = {}
    print("\n--- 10.2(c) Prosedur Dudewicz-Dalal (JaamSim, k=2, n0=20, P*=0.90, d*=0.4) ---")

    for name, maker, s1_off, s2_off, bseed, final_fname in [
        ("Zippytel", make_zippytel_cfg, 500, 5000, 121, "Soal_10_2_Zippytel.cfg"),
        ("Klunkytel", make_klunkytel_cfg, 600, 6000, 221, "Soal_10_2_Klunkytel.cfg"),
    ]:
        c1 = MODEL_DIR / f"_run_10_2c_{name.lower()}_s1.cfg"
        c1.write_text(maker(n0, seed_offset=s1_off, base_seed=bseed), encoding="ascii")
        stage1 = [row[0] for row in run_jaamsim_cfg(c1)]
        m1, s2_1, sd_1 = sample_stats(stage1)
        ni_raw = (h1_2 ** 2 * s2_1) / (d_star_2 ** 2)
        ni = max(n0 + 1, math.ceil(ni_raw))
        n_add = ni - n0

        c2 = MODEL_DIR / f"_run_10_2c_{name.lower()}_s2.cfg"
        c2.write_text(maker(n_add, seed_offset=s2_off, base_seed=bseed + 2), encoding="ascii")
        stage2 = [row[0] for row in run_jaamsim_cfg(c2)]
        m2 = sum(stage2) / len(stage2)

        term = 1.0 - (ni / n0) * (1.0 - (n_add * (d_star_2 ** 2)) / (h1_2 ** 2 * s2_1))
        w1 = (n0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        x_tilde = w1 * m1 + w2 * m2

        # Simpan file .cfg utama yang rapi untuk dibuka di GUI JaamSim
        (MODEL_DIR / final_fname).write_text(maker(ni, seed_offset=s1_off, base_seed=bseed), encoding="ascii")

        dd_10_2[name] = {
            "stage1": stage1, "stage2": stage2,
            "X_bar_1": m1, "S2_1": s2_1, "S_1": sd_1,
            "N_i_raw": ni_raw, "N_i": ni, "N_add": n_add,
            "X_bar_2": m2, "W_i1": w1, "W_i2": w2, "X_tilde": x_tilde,
        }
        print(f"  {name:<10} | X_bar1={m1:.4f} | S^2={s2_1:.4f} | N_i={ni:>4} (+{n_add:>3}) | X_bar2={m2:.4f} | W1={w1:.4f} | X_tilde={x_tilde:.4f}")

    best_10_2 = min(dd_10_2.items(), key=lambda kv: kv[1]["X_tilde"])[0]
    print(f"  >>> Sistem terbaik 10.2(c): {best_10_2} (X_tilde = {dd_10_2[best_10_2]['X_tilde']:.6f} menit)")

    # ------------------------------------------------------------------
    # SOAL 10.4: MODEL JOB-SHOP (LAW SEC. 2.7) + PROSEDUR DD
    # ------------------------------------------------------------------
    print("\n--- Soal 10.4: Validasi Sistem Eksisting [3, 2, 4, 3, 1] (JaamSim, 20 Replikasi) ---")
    cfg_base = MODEL_DIR / "Soal_10_4_JobShop_Baseline.cfg"
    cfg_base.write_text(make_jobshop_cfg("Baseline", [3, 2, 4, 3, 1], 20, seed_offset=1000, base_seed=100), encoding="ascii")
    base_rows = run_jaamsim_cfg(cfg_base)
    base_delays = [r[0] for r in base_rows]
    base_utils_mean = [sum(r[i + 1] for r in base_rows) / len(base_rows) for i in range(5)]
    base_mean, base_var, base_sd = sample_stats(base_delays)
    print(f"  Rata-rata Overall Job Total Delay = {base_mean:.4f} jam (S={base_sd:.4f}, S^2={base_var:.4f})")
    print("  Rata-rata Utilisasi WS 1..5       =", ", ".join(f"WS{i+1}: {u:.3f}" for i, u in enumerate(base_utils_mean)))

    d_star_4 = 1.0
    h1_4 = 2.342
    configs_10_4 = [
        ("Alt A: Tambah Mesin WS 1", "Alt A (+WS 1)", [4, 2, 4, 3, 1], 2000, 20000, 200, "Soal_10_4_JobShop_AltA_WS1.cfg"),
        ("Alt B: Tambah Mesin WS 2", "Alt B (+WS 2)", [3, 3, 4, 3, 1], 3000, 30000, 300, "Soal_10_4_JobShop_AltB_WS2.cfg"),
        ("Alt C: Tambah Mesin WS 4", "Alt C (+WS 4)", [3, 2, 4, 4, 1], 4000, 40000, 400, "Soal_10_4_JobShop_AltC_WS4.cfg"),
    ]

    dd_10_4 = {}
    print("\n--- Soal 10.4: Prosedur Dudewicz-Dalal (JaamSim, k=3, n0=20, P*=0.90, d*=1.0, h1=2.342) ---")
    for name, short_lbl, mach, s1_off, s2_off, bseed, final_fname in configs_10_4:
        c1 = MODEL_DIR / f"_run_10_4_{bseed}_s1.cfg"
        c1.write_text(make_jobshop_cfg(short_lbl, mach, n0, seed_offset=s1_off, base_seed=bseed), encoding="ascii")
        rows_s1 = run_jaamsim_cfg(c1)
        stage1 = [r[0] for r in rows_s1]
        utils_s1 = [sum(r[i + 1] for r in rows_s1) / len(rows_s1) for i in range(5)]

        m1, s2_1, sd_1 = sample_stats(stage1)
        ni_raw = (h1_4 ** 2 * s2_1) / (d_star_4 ** 2)
        ni = max(n0 + 1, math.ceil(ni_raw))
        n_add = ni - n0

        c2 = MODEL_DIR / f"_run_10_4_{bseed}_s2.cfg"
        c2.write_text(make_jobshop_cfg(short_lbl, mach, n_add, seed_offset=s2_off, base_seed=bseed + 50), encoding="ascii")
        rows_s2 = run_jaamsim_cfg(c2)
        stage2 = [r[0] for r in rows_s2]
        m2 = sum(stage2) / len(stage2)

        term = 1.0 - (ni / n0) * (1.0 - (n_add * (d_star_4 ** 2)) / (h1_4 ** 2 * s2_1))
        w1 = (n0 / ni) * (1.0 + math.sqrt(max(0.0, term)))
        w2 = 1.0 - w1
        x_tilde = w1 * m1 + w2 * m2

        # Simpan model .cfg utama untuk dibuka langsung di GUI JaamSim
        (MODEL_DIR / final_fname).write_text(
            make_jobshop_cfg(short_lbl, mach, ni, seed_offset=s1_off, base_seed=bseed),
            encoding="ascii",
        )

        dd_10_4[name] = {
            "machines": mach, "seed": bseed,
            "stage1": stage1, "stage2": stage2,
            "X_bar_1": m1, "S2_1": s2_1, "S_1": sd_1,
            "N_i_raw": ni_raw, "N_i": ni, "N_add": n_add,
            "X_bar_2": m2, "W_i1": w1, "W_i2": w2, "X_tilde": x_tilde,
            "mean_utils_stage1": utils_s1,
        }
        print(
            f"  {name:<25} {mach} | X_bar1={m1:.4f} | S^2={s2_1:.4f} | "
            f"N_i={ni:>4} (+{n_add:>3}) | X_bar2={m2:.4f} | W1={w1:.4f} | X_tilde={x_tilde:.4f} jam"
        )

    best_10_4 = min(dd_10_4.items(), key=lambda kv: kv[1]["X_tilde"])[0]
    print(f"  >>> Rekomendasi terbaik Soal 10.4: {best_10_4} (X_tilde = {dd_10_4[best_10_4]['X_tilde']:.6f} jam)")

    # Bersihkan file sementara _run_*
    for f in MODEL_DIR.glob("_run_*"):
        f.unlink()

    elapsed = round(time.time() - t0, 2)
    output = {
        "meta": {
            "tool": "JaamSim 2026-05",
            "simpy_version": "JaamSim 2026-05",
            "elapsed_seconds": elapsed,
        },
        "soal_10_2": {
            "params": {
                "mean_interarrival": 1.0,
                "zippytel": {"servers": 1, "mean_service": 0.9},
                "klunkytel": {"servers": 2, "mean_service": 1.8},
                "num_customers": 100,
            },
            "part_a": {
                "n1": 5, "n2": 5, "X1": x1_a, "X2": x2_a, "Z": z_a,
                "Z_bar": z_bar_a, "S2_Z": s2_z_a, "S_Z": s_z_a,
                "df": df_a, "t_crit": t_crit_a, "SE": se_a, "half_width": hw_a,
                "CI_lower": ci_a[0], "CI_upper": ci_a[1],
            },
            "part_b": {
                "n1": 5, "n2": 10, "X1": x1_b, "X2": x2_b,
                "X1_bar": m1_b, "S2_1": v1_b, "S_1": sd1_b,
                "X2_bar": m2_b, "S2_2": v2_b, "S_2": sd2_b,
                "diff": diff_b, "f_hat_exact": f_hat_exact, "df": df_b,
                "t_crit": t_crit_b, "SE": se_b, "half_width": hw_b,
                "CI_lower": ci_b[0], "CI_upper": ci_b[1],
            },
            "part_c": {
                "k": 2, "n0": n0, "P_star": 0.90, "d_star": d_star_2, "h1": h1_2,
                "systems": dd_10_2, "best_system": best_10_2,
            },
        },
        "soal_10_4": {
            "params": {
                "interarrival_mean": 0.25, "warmup_hours": 80.0,
                "run_length_hours": 720.0, "total_hours": 800.0,
                "k": 3, "n0": n0, "P_star": 0.90, "d_star": d_star_4, "h1": h1_4,
            },
            "baseline": {
                "machines": [3, 2, 4, 3, 1], "replications": base_delays,
                "mean": base_mean, "var": base_var, "sd": base_sd,
                "mean_utils": base_utils_mean, "law_sec_2_7_3_single_rep": 10.9,
            },
            "alternatives": dd_10_4,
            "best_alternative": best_10_4,
            "law_sec_2_7_3_reference": {
                "Baseline [3,2,4,3,1]": 10.9,
                "Alt A: Tambah Mesin WS 1": 8.1,
                "Alt B: Tambah Mesin WS 2": 7.6,
                "Alt C: Tambah Mesin WS 4": 7.5,
            },
        },
    }

    out_path = BASE_DIR / "hasil_simulasi.json"
    out_path.write_text(json.dumps(output, indent=2), encoding="utf-8")
    print("=" * 80)
    print(f"Seluruh simulasi JaamSim selesai dalam {elapsed:.2f} detik!")
    print(f"Model .cfg tersimpan di: {MODEL_DIR}")
    print(f"Data hasil tersimpan di: {out_path}")
    print("=" * 80)


if __name__ == "__main__":
    main()
