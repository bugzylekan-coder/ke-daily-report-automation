#!/bin/bash
# Rebuild days of a month that is NOT the current one (backfill / correction).
#
#   ./refresh_month.sh SEPTEMBER 2026 30 15 30 --force-days=15,22,23,26
#                      MONTH  YEAR  LEN FIRST LAST
#
# LEN is the LENGTH OF THE MONTH (it drives the BandHos column); FIRST/LAST only
# choose which days to rebuild. Keep them separate - passing the last day as the
# month length silently recomputes BandHos over the wrong number of days.
#
# Deliberately does NOT call run_daily_pipeline.js: its step 1 copies the newest
# matching source out of ~/Downloads, which during a backfill is the WRONG month,
# and its energy-alignment step is pinned to the current month. Sources and the
# ledger template must already be the month being built.
#
# --force-days=a,b,c re-computes those days' frozen ledger rows from the current
# sources. Every other day keeps the figure frozen at the time it was reported.
# Changing a frozen row shifts every later month-to-date, so rebuild from the
# EARLIEST forced day through the end of the month.
set -u
cd "$(dirname "$0")"

FORCE_DAYS=""
args=()
for a in "$@"; do
  case "$a" in
    --force-days=*) FORCE_DAYS="${a#*=}" ;;
    *) args+=("$a") ;;
  esac
done
set -- "${args[@]}"

MONTH="$1"; YEAR="$2"; LEN="$3"; FIRST="${4:-1}"; LAST="${5:-$LEN}"
LOG="output/refresh_${MONTH}_${YEAR}.log"
: > "$LOG"
INTER_DIR="output/intermediate"; mkdir -p "$INTER_DIR"

say () { echo "$*" | tee -a "$LOG"; }
run () { local label="$1"; shift
  if ! "$@" >> "$LOG" 2>&1; then say "!! FAILED: $label"; say "   command: $*"; tail -15 "$LOG"; exit 1; fi; }
forced () { case ",$FORCE_DAYS," in *",$1,"*) return 0;; *) return 1;; esac; }

say "refreshing $MONTH $YEAR, days $FIRST..$LAST of a $LEN-day month${FORCE_DAYS:+  (ledger forced on: $FORCE_DAYS)}  ($(date '+%H:%M:%S'))"
for d in $(seq "$FIRST" "$LAST"); do
  D=$(printf '%02d' "$d")
  SRC="output/KE_Network_Dashboard_${D} ${MONTH} ${YEAR}.xlsx"
  UPD="output/KE_Network_Dashboard_Updated_${D} ${MONTH} ${YEAR}.xlsx"
  FL=""; forced "$d" && FL="--force-ledger"
  t0=$(date +%s)
  say "--- day $D ${FL:+[ledger forced]}---"
  run "populate_dashboard $d"  node populate_dashboard.js "$d" "$MONTH" "$YEAR" $FL
  run "generate_report $d"     node generate_report.js "$d" "$MONTH" "$YEAR"
  run "fix_energy_analysis $d" node fix_energy_analysis.js "$SRC"
  run "repair source $d"       node repair_report_workbook.js "$SRC" "$d" "$LEN"
  run "build_updated $d"       node build_updated_report.js "$d" "$MONTH" "$YEAR"
  run "interruptions $d"       node populate_new_interruptions.js "$d" "$MONTH" "$YEAR" --in "$UPD" --out "$UPD"
  run "recalc $d"              ./recalc_workbook.sh "$UPD"
  run "repair updated $d"      node repair_report_workbook.js "$UPD" "$d" "$LEN"
  # publish: the Updated workbook becomes THE dashboard (see make_report.sh)
  mv -f "$SRC" "$INTER_DIR/$(basename "$SRC")"
  mv -f "$UPD" "$SRC"
  say "    day $D done in $(( $(date +%s) - t0 ))s"
done
say "ALL DAYS REBUILT ($(date '+%H:%M:%S'))"
