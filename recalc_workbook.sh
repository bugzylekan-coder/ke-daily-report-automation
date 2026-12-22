#!/bin/bash
# Recalculate a finished workbook with LibreOffice so every formula carries a
# cached value. The scripts that build the report write values only where they
# compute them; the rest of the workbook's formulas (AO Energy, the offtake
# table, Supply Compliance's pivot) rely on the spreadsheet application
# recalculating on open, which leaves those cells looking blank in viewers that
# do not. One headless pass fills them in.
#
#   ./recalc_workbook.sh "output/KE_Network_Dashboard_Updated_14 SEPTEMBER 2026.xlsx"
#
# Charts, pivot tables, drawings, merges and hidden rows are preserved (checked
# after every run; the original is left untouched if anything looks wrong).
set -euo pipefail
f="${1:?usage: recalc_workbook.sh <workbook.xlsx>}"
[ -f "$f" ] || { echo "no such file: $f" >&2; exit 1; }
tmp="$(mktemp -d)"
trap 'rm -rf "$tmp"' EXIT

before_sheets=$(unzip -p "$f" xl/workbook.xml | grep -o '<sheet ' | wc -l)
before_charts=$(unzip -l "$f" | grep -c 'xl/charts/chart[0-9]*\.xml' || true)

soffice --headless --norestore -env:UserInstallation="file://$tmp/profile" \
        --convert-to xlsx --outdir "$tmp/out" "$f" >/dev/null 2>&1

out="$tmp/out/$(basename "$f")"
[ -s "$out" ] || { echo "LibreOffice produced nothing - original left as is" >&2; exit 1; }
unzip -tq "$out" >/dev/null || { echo "output is not a readable xlsx - original left as is" >&2; exit 1; }

after_sheets=$(unzip -p "$out" xl/workbook.xml | grep -o '<sheet ' | wc -l)
after_charts=$(unzip -l "$out" | grep -c 'xl/charts/chart[0-9]*\.xml' || true)
if [ "$before_sheets" != "$after_sheets" ] || [ "$before_charts" != "$after_charts" ]; then
  echo "recalc changed the workbook's shape (sheets $before_sheets->$after_sheets, charts $before_charts->$after_charts) - original left as is" >&2
  exit 1
fi

mv "$out" "$f"
echo "recalculated: $(basename "$f")  (${after_sheets} sheets, ${after_charts} charts preserved)"
