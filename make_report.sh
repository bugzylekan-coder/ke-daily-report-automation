#!/bin/bash
# The daily job, end to end. One command, one deliverable.
#
#   ./make_report.sh                 -> yesterday
#   ./make_report.sh 2 OCTOBER 2026  -> a specific day
#   ./make_report.sh 2 OCTOBER 2026 --no-fetch   -> keep the area-sheet cache
#
# WHY THIS EXISTS
# The pipeline builds the report in two stages. populate_dashboard.js owns the
# ledger, the readings and the HTML/email, and writes an OLD-LAYOUT workbook;
# build_updated_report.js then transplants those values into the Updated design,
# which is the layout we actually publish - it is the one with the new-format
# 33KV table, the populated 11KV DAILY INTERRUPTION table and a filled bottom
# load-reading table. The old-layout workbook has none of those (its 11kV table
# was never written by anything, and its bottom table caches as zeros because it
# relies on Excel recalculating on open), so it is an INTERMEDIATE, not a
# deliverable. This script keeps it out of the way and publishes the Updated
# workbook under the plain KE_Network_Dashboard_<date>.xlsx name.
#
# Order matters: generate_report.js reads the old-layout workbook, so the rename
# happens last. repair_report_workbook.js must run AFTER the recalc, because the
# recalc does not refresh plain cross-sheet references such as the offtake
# table's =MYTO!AA12 column.
set -u
cd "$(dirname "$0")"

MONTHS=(JANUARY FEBRUARY MARCH APRIL MAY JUNE JULY AUGUST SEPTEMBER OCTOBER NOVEMBER DECEMBER)
# --force-ledger re-computes this day's frozen ledger row from the current
# sources. Only for correcting history: a frozen row is meant to keep the figure
# that was reported at the time, and changing it shifts every later month-to-date.
FORCE=""
# The 26 area interruption sheets are the ONLY source of the 11kV table, and
# they are fetched into sources/area_sheets/ by a separate script. Nothing in
# the pipeline refreshed them, so a run used whatever happened to be on disk and
# could under-count the affected 11kV feeders. The fetch is now part of the job.
# --no-fetch keeps the cache (re-running a day on the same sources).
FETCH=1
for a in "$@"; do
  [ "$a" = "--force-ledger" ] && FORCE="--force-ledger"
  [ "$a" = "--no-fetch" ] && FETCH=0
done
set -- $(for a in "$@"; do case "$a" in --force-ledger|--no-fetch) ;; *) echo "$a";; esac; done)

if [ "$#" -ge 3 ]; then
  DAY="$1"; MONTH="$(echo "$2" | tr '[:lower:]' '[:upper:]')"; YEAR="$3"
else
  DAY=$(date -d yesterday +%-d); MONTH=${MONTHS[$(( $(date -d yesterday +%-m) - 1 ))]}; YEAR=$(date -d yesterday +%Y)
fi
MIDX=0; for i in "${!MONTHS[@]}"; do [ "${MONTHS[$i]}" = "$MONTH" ] && MIDX=$i; done
LEN=$(date -d "$YEAR-$((MIDX+1))-01 +1 month -1 day" +%-d)
D=$(printf '%02d' "$DAY")

INTER_DIR="output/intermediate"
SRC="output/KE_Network_Dashboard_${D} ${MONTH} ${YEAR}.xlsx"      # old layout, intermediate
UPD="output/KE_Network_Dashboard_Updated_${D} ${MONTH} ${YEAR}.xlsx"
mkdir -p "$INTER_DIR"

step () { echo; echo "### $1"; shift; "$@" || { echo "!! FAILED: $*"; exit 1; }; }

echo "======================================================================"
echo " KE daily report: ${D} ${MONTH} ${YEAR}  (${LEN}-day month)"
echo "======================================================================"

if [ "$FETCH" = 1 ]; then
  step "0    refresh the 26 area interruption sheets (11kV source)" ./fetch_area_sheets.sh
else
  echo; echo "### 0    area sheets: using the cache on disk (--no-fetch)"
fi

step "1-6  pipeline (ledger, readings, HTML, email, raw data, alignment)${FORCE:+  [$FORCE]}" \
     node run_daily_pipeline.js "$DAY" "$MONTH" "$YEAR" $FORCE
step "7    transplant into the Updated design" \
     node build_updated_report.js "$DAY" "$MONTH" "$YEAR"
step "8    fill the 33KV + 11KV DAILY INTERRUPTION tables" \
     node populate_new_interruptions.js "$DAY" "$MONTH" "$YEAR" --in "$UPD" --out "$UPD"
step "9    recalculate every formula cache" \
     ./recalc_workbook.sh "$UPD"
step "10   repair offtake MYTO column / TOTAL KAEDC (must follow the recalc)" \
     node repair_report_workbook.js "$UPD" "$DAY" "$LEN"

# ---- publish: the Updated workbook becomes THE dashboard -------------------
mv -f "$SRC" "$INTER_DIR/$(basename "$SRC")"
mv -f "$UPD" "$SRC"
echo
echo "======================================================================"
echo " deliverable : $SRC"
echo "               output/KE_Network_Dashboard_${D}_${MONTH}_${YEAR}.html"
echo "               output/Daily_Report_Email_${D}_${MONTH}_${YEAR}.txt"
echo " intermediate: $INTER_DIR/$(basename "$SRC")   (not for sending)"
echo "======================================================================"
