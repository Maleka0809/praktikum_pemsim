#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
MODEL_DIR="$SCRIPT_DIR/SIMULATION_PROJECT/SOAL_10_4/MODEL"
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

resolve_cfg() {
  case "${1:-}" in
    preview-base|preview-baseline) echo "Preview_1Rep_Baseline.cfg" ;;
    preview-altb|preview)          echo "Preview_1Rep_AltB_WS2.cfg" ;;
    baseline|base)                 echo "Baseline.cfg" ;;
    alta|alt-a)                    echo "AltA_WS1.cfg" ;;
    altb|alt-b)                    echo "AltB_WS2.cfg" ;;
    altc|alt-c)                    echo "AltC_WS4.cfg" ;;
    *) return 1 ;;
  esac
}

usage() {
  cat <<'EOF'
Usage:
  ./demo_10_4.sh headless [SCENARIO]   Run JaamSim headless (-h) in /tmp and print parsed KPIs
  ./demo_10_4.sh gui [SCENARIO]        Launch JaamSim GUI in /tmp (repo stays git-clean)
  ./demo_10_4.sh list                  List available Soal 10.4 model aliases

Scenarios:
  preview-altb   Preview_1Rep_AltB_WS2.cfg  (1 rep, PrintReport TRUE, default for gui)
  preview-base   Preview_1Rep_Baseline.cfg  (1 rep, PrintReport TRUE)
  baseline       Baseline.cfg               (20 reps, [3,2,4,3,1])
  alta           AltA_WS1.cfg               (186 reps, [4,2,4,3,1])
  altb           AltB_WS2.cfg               (23 reps, [3,3,4,3,1])
  altc           AltC_WS4.cfg               (110 reps, [3,2,4,4,1])
  all            Run all 6 scenarios (headless default)

Examples:
  ./demo_10_4.sh headless
  ./demo_10_4.sh headless baseline
  ./demo_10_4.sh gui preview-altb
EOF
}

stage_cfg() {
  local cfg_name="$1"
  local src="$MODEL_DIR/$cfg_name"
  if [[ ! -f "$src" ]]; then
    echo "ERROR: Missing model file: $src" >&2
    return 1
  fi
  mkdir -p "$WORK_DIR"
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

run_headless_one() {
  local alias_name="$1"
  local cfg_name
  cfg_name="$(resolve_cfg "$alias_name")" || {
    echo "ERROR: Unknown scenario '$alias_name'" >&2
    usage >&2
    return 1
  }
  stage_cfg "$cfg_name"
  local stem="${cfg_name%.cfg}"
  (cd "$WORK_DIR" && "${JAAMSIM_CMD[@]}" "$cfg_name" -h > "$stem.log" 2>&1)
  print_dat_summary "$alias_name" "$WORK_DIR/$stem.dat"
}

run_gui_one() {
  local alias_name="${1:-preview-altb}"
  local cfg_name
  cfg_name="$(resolve_cfg "$alias_name")" || {
    echo "ERROR: Unknown scenario '$alias_name'" >&2
    usage >&2
    return 1
  }
  if [[ -z "${DISPLAY:-}" && -z "${WAYLAND_DISPLAY:-}" ]]; then
    echo "ERROR: No DISPLAY or WAYLAND_DISPLAY set for JaamSim GUI." >&2
    return 1
  fi
  stage_cfg "$cfg_name"
  echo "Launching JaamSim GUI for $cfg_name in $WORK_DIR ..."
  echo "Press Run (Play) inside JaamSim to run 800 h (80 h warm-up + 720 h observation)."
  (cd "$WORK_DIR" && exec "${JAAMSIM_CMD[@]}" "$cfg_name")
}

main() {
  local mode="${1:-help}"
  case "$mode" in
    -h|--help|help)
      usage
      return 0
      ;;
    list)
      usage
      return 0
      ;;
    headless)
      resolve_jaamsim
      local target="${2:-all}"
      echo "Workdir: $WORK_DIR"
      echo "Model  : $MODEL_DIR"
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
      run_gui_one "${2:-preview-altb}"
      ;;
    *)
      if resolve_cfg "$mode" >/dev/null 2>&1; then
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
