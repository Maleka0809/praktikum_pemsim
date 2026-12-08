#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
LEGACY_MODEL_DIR="$SCRIPT_DIR/SIMULATION_PROJECT/SOAL_10_4/MODEL"
PROJ_DIR="$SCRIPT_DIR/Project_Simulasi_10_4"
WORK_DIR="${JAAMSIM_DEMO_WORKDIR:-/tmp/jaamsim_demo_10_4}"

resolve_jaamsim() {
  if command -v jaamsim-2026-05 >/dev/null 2>&1; then
    JAAMSIM_CMD=(jaamsim-2026-05)
    return 0
  fi
  if [[ -x "$HOME/.local/bin/jaamsim-2026-05" ]]; then
    JAAMSIM_CMD=("$HOME/.local/bin/jaamsim-2026-05")
    return 0
  fi
  local jar="$HOME/.local/share/jaamsim/JaamSim2026-05.jar"
  local jre_java="$HOME/.local/share/jaamsim/jre/bin/java"
  if [[ -x "$jre_java" && -f "$jar" ]]; then
    JAAMSIM_CMD=("$jre_java" -jar "$jar")
    return 0
  fi
  if command -v java >/dev/null 2>&1 && [[ -f "$jar" ]]; then
    JAAMSIM_CMD=(java -jar "$jar")
    return 0
  fi
  echo "ERROR: jaamsim-2026-05 or JaamSim2026-05.jar not found." >&2
  return 1
}

resolve_cfg_path() {
  case "${1:-}" in
    master-base)                   echo "$PROJ_DIR/Master_10_4_Baseline.cfg" ;;
    master-altb)                   echo "$PROJ_DIR/Master_10_4_AltB.cfg" ;;
    base-20)                       echo "$PROJ_DIR/Soal_10_4_Baseline_20Rep.cfg" ;;
    t1-alta)                       echo "$PROJ_DIR/Soal_10_4_Tahap1_AltA.cfg" ;;
    t1-altb)                       echo "$PROJ_DIR/Soal_10_4_Tahap1_AltB.cfg" ;;
    t1-altc)                       echo "$PROJ_DIR/Soal_10_4_Tahap1_AltC.cfg" ;;
    t2-alta)                       echo "$PROJ_DIR/Soal_10_4_Tahap2_AltA.cfg" ;;
    t2-altb)                       echo "$PROJ_DIR/Soal_10_4_Tahap2_AltB.cfg" ;;
    t2-altc)                       echo "$PROJ_DIR/Soal_10_4_Tahap2_AltC.cfg" ;;
    preview-base|preview-baseline) echo "$LEGACY_MODEL_DIR/Preview_1Rep_Baseline.cfg" ;;
    preview-altb|preview)          echo "$LEGACY_MODEL_DIR/Preview_1Rep_AltB_WS2.cfg" ;;
    baseline|base)                 echo "$LEGACY_MODEL_DIR/Baseline.cfg" ;;
    alta|alt-a)                    echo "$LEGACY_MODEL_DIR/AltA_WS1.cfg" ;;
    altb|alt-b)                    echo "$LEGACY_MODEL_DIR/AltB_WS2.cfg" ;;
    altc|alt-c)                    echo "$LEGACY_MODEL_DIR/AltC_WS4.cfg" ;;
    *) return 1 ;;
  esac
}

usage() {
  cat <<'EOF'
Usage:
  ./demo_10_4.sh dd                    Run all 9 Project_Simulasi_10_4 models in /tmp and compute Dudewicz-Dalal via awk
  ./demo_10_4.sh headless [SCENARIO]   Run JaamSim headless (-h) in /tmp and print parsed KPIs
  ./demo_10_4.sh gui [SCENARIO]        Launch JaamSim GUI in /tmp (repo stays git-clean)
  ./demo_10_4.sh list                  List available Soal 10.4 model aliases

Project_Simulasi_10_4 aliases (JaamSim-only separated phases):
  master-base    Master_10_4_Baseline.cfg       (1 rep, PrintReport TRUE)
  master-altb    Master_10_4_AltB.cfg           (1 rep, PrintReport TRUE, default for gui)
  base-20        Soal_10_4_Baseline_20Rep.cfg   (20 reps, [3,2,4,3,1])
  t1-alta        Soal_10_4_Tahap1_AltA.cfg      (20 reps, [4,2,4,3,1])
  t1-altb        Soal_10_4_Tahap1_AltB.cfg      (20 reps, [3,3,4,3,1])
  t1-altc        Soal_10_4_Tahap1_AltC.cfg      (20 reps, [3,2,4,4,1])
  t2-alta        Soal_10_4_Tahap2_AltA.cfg      (65 reps, seed 6200/+62000)
  t2-altb        Soal_10_4_Tahap2_AltB.cfg      (97 reps, seed 6300/+63000)
  t2-altc        Soal_10_4_Tahap2_AltC.cfg      (37 reps, seed 6400/+64000)

Combined legacy aliases (SIMULATION_PROJECT/SOAL_10_4/MODEL):
  preview-base, preview-altb, baseline, alta, altb, altc, all

Examples:
  ./demo_10_4.sh dd
  ./demo_10_4.sh gui master-altb
  ./demo_10_4.sh headless baseline
EOF
}

stage_cfg() {
  local src="$1"
  if [[ ! -f "$src" ]]; then
    echo "ERROR: Missing model file: $src" >&2
    return 1
  fi
  mkdir -p "$WORK_DIR"
  local cfg_name
  cfg_name="$(basename "$src")"
  local stem="${cfg_name%.cfg}"
  rm -f "$WORK_DIR/$stem.dat" "$WORK_DIR/$stem.rep" "$WORK_DIR/$stem.log"
  cp -f "$src" "$WORK_DIR/$cfg_name"
}

print_dat_summary() {
  local label="$1"
  local dat_file="$2"
  if [[ ! -f "$dat_file" ]]; then
    echo "ERROR: Missing output file: $dat_file" >&2
    return 1
  fi
  awk -F'\t' -v label="$label" '
    NR == 1 { next }
    $1 != "" && $2 != "" {
      reps = $2
      d = $3; hw = ""
      u1 = $5; u2 = $7; u3 = $9; u4 = $11; u5 = $13
    }
    $1 != "" && $2 == "" {
      has_summary = 1
      d = $3; hw = $4
      u1 = $5; u2 = $7; u3 = $9; u4 = $11; u5 = $13
    }
    END {
      if (d == "") {
        printf "%-14s | NO DATA\n", label
        exit 1
      }
      if (has_summary && hw != "") {
        printf "%-14s | reps=%-3s | delay=%8.4f +- %6.4f h | WS1=%5.1f%% WS2=%5.1f%% WS3=%5.1f%% WS4=%5.1f%% WS5=%5.1f%%\n",
          label, reps, d+0, hw+0, u1*100, u2*100, u3*100, u4*100, u5*100
      } else {
        printf "%-14s | reps=%-3s | delay=%8.4f h           | WS1=%5.1f%% WS2=%5.1f%% WS3=%5.1f%% WS4=%5.1f%% WS5=%5.1f%%\n",
          label, reps, d+0, u1*100, u2*100, u3*100, u4*100, u5*100
      }
    }
  ' "$dat_file"
}

compute_dd_row() {
  local label="$1"
  local s1_dat="$2"
  local s2_dat="$3"
  awk -F'\t' -v label="$label" -v h1=2.342 -v dstar=1.0 '
    FNR == 1 { next }
    NR == FNR {
      if ($1 != "" && $2 != "") {
        n1++; x1[n1] = $3 + 0; sum1 += $3 + 0
      }
      next
    }
    {
      if ($1 != "" && $2 != "") {
        n2++; sum2 += $3 + 0
      }
    }
    END {
      m1 = sum1 / n1
      for (i = 1; i <= n1; i++) ss1 += (x1[i] - m1) ^ 2
      s2 = ss1 / (n1 - 1)
      ni_raw = (h1 * h1 * s2) / (dstar * dstar)
      ni = int(ni_raw)
      if (ni_raw > ni) ni++
      if (ni < n1 + 1) ni = n1 + 1
      m2 = sum2 / n2
      term = 1.0 - (ni / n1) * (1.0 - ((ni - n1) * dstar * dstar) / (h1 * h1 * s2))
      if (term < 0) term = 0
      w1 = (n1 / ni) * (1.0 + sqrt(term))
      w2 = 1.0 - w1
      xtilde = w1 * m1 + w2 * m2
      printf "%-12s | X1=%7.4f | S2=%7.4f | N=%3d (+%-3d) | X2=%7.4f | W1=%6.4f | W2=%6.4f | X_tilde=%7.4f h\n",
        label, m1, s2, ni, n2, m2, w1, w2, xtilde
    }
  ' "$s1_dat" "$s2_dat"
}

run_headless_one() {
  local alias_name="$1"
  local src
  src="$(resolve_cfg_path "$alias_name")" || {
    echo "ERROR: Unknown scenario '$alias_name'" >&2
    usage >&2
    return 1
  }
  stage_cfg "$src"
  local cfg_name
  cfg_name="$(basename "$src")"
  local stem="${cfg_name%.cfg}"
  (cd "$WORK_DIR" && "${JAAMSIM_CMD[@]}" "$cfg_name" -h > "$stem.log" 2>&1)
  print_dat_summary "$alias_name" "$WORK_DIR/$stem.dat"
}

run_dd_suite() {
  echo "Workdir: $WORK_DIR"
  echo "Project: $PROJ_DIR"
  printf -- "------------------------------------------------------------------------------------------------------------\n"
  local aliases=(master-base master-altb base-20 t1-alta t1-altb t1-altc t2-alta t2-altb t2-altc)
  for a in "${aliases[@]}"; do
    run_headless_one "$a"
    local src cfg_name stem
    src="$(resolve_cfg_path "$a")"
    cfg_name="$(basename "$src")"
    stem="${cfg_name%.cfg}"
    diff -q "$WORK_DIR/$stem.dat" "$PROJ_DIR/$stem.dat" >/dev/null || {
      echo "ERROR: $stem.dat differs from committed $PROJ_DIR/$stem.dat" >&2
      return 1
    }
  done
  printf -- "------------------------------------------------------------------------------------------------------------\n"
  echo "Dudewicz-Dalal Summary (k=3, n0=20, P*=0.90, d*=1.0 h, h1=2.342, computed in awk from JaamSim .dat):"
  compute_dd_row "Alt A (+WS1)" "$WORK_DIR/Soal_10_4_Tahap1_AltA.dat" "$WORK_DIR/Soal_10_4_Tahap2_AltA.dat"
  compute_dd_row "Alt B (+WS2)" "$WORK_DIR/Soal_10_4_Tahap1_AltB.dat" "$WORK_DIR/Soal_10_4_Tahap2_AltB.dat"
  compute_dd_row "Alt C (+WS4)" "$WORK_DIR/Soal_10_4_Tahap1_AltC.dat" "$WORK_DIR/Soal_10_4_Tahap2_AltC.dat"
  printf -- "------------------------------------------------------------------------------------------------------------\n"
  echo "All 9 .dat outputs match Project_Simulasi_10_4/*.dat byte-for-byte."
}

run_gui_one() {
  local alias_name="${1:-master-altb}"
  local src
  src="$(resolve_cfg_path "$alias_name")" || {
    echo "ERROR: Unknown scenario '$alias_name'" >&2
    usage >&2
    return 1
  }
  if [[ -z "${DISPLAY:-}" && -z "${WAYLAND_DISPLAY:-}" ]]; then
    echo "ERROR: No DISPLAY or WAYLAND_DISPLAY set for JaamSim GUI." >&2
    return 1
  fi
  stage_cfg "$src"
  local cfg_name
  cfg_name="$(basename "$src")"
  echo "Launching JaamSim GUI for $cfg_name in $WORK_DIR ..."
  echo "Press Run (Play) inside JaamSim to run 800 h (80 h warm-up + 720 h observation)."
  (cd "$WORK_DIR" && exec "${JAAMSIM_CMD[@]}" "$cfg_name")
}

main() {
  local mode="${1:-help}"
  case "$mode" in
    -h|--help|help|list)
      usage
      return 0
      ;;
    dd)
      resolve_jaamsim
      run_dd_suite
      ;;
    headless)
      resolve_jaamsim
      local target="${2:-all}"
      echo "Workdir: $WORK_DIR"
      printf -- "------------------------------------------------------------------------------------------------------------\n"
      if [[ "$target" == "all" ]]; then
        for s in preview-base preview-altb baseline alta altb altc; do
          run_headless_one "$s"
        done
      else
        run_headless_one "$target"
      fi
      printf -- "------------------------------------------------------------------------------------------------------------\n"
      echo "Logs, .dat, and .rep saved in: $WORK_DIR"
      ;;
    gui)
      resolve_jaamsim
      run_gui_one "${2:-master-altb}"
      ;;
    *)
      if resolve_cfg_path "$mode" >/dev/null 2>&1; then
        resolve_jaamsim
        run_headless_one "$mode"
      else
        echo "ERROR: Unknown command '$mode'" >&2
        usage >&2
        return 1
      fi
      ;;
  esac
}

main "$@"
