#!/bin/bash
# Refresh the 25 area interruption sheets (11kV source) from the Google Drive
# month folder into sources/area_sheets/.
#
# Reads sources/area_sheets/_ids.txt, one sheet per line: <google-sheet-id> <NAME>
# The sheets must be readable by whoever runs this. Files that fail to download
# (Google rate-limits parallel exports) are retried once, serially.
set -u
DIR="$(cd "$(dirname "$0")" && pwd)/sources/area_sheets"
IDS="$DIR/_ids.txt"
[ -f "$IDS" ] || { echo "missing $IDS (one '<google-sheet-id> <NAME>' per line)" >&2; exit 1; }
fetch () { # id name
  curl -sL --max-time 60 -o "$DIR/$2.xlsx.tmp" \
    "https://docs.google.com/spreadsheets/d/$1/export?format=xlsx" &&
  head -c4 "$DIR/$2.xlsx.tmp" | grep -q 'PK' &&
  mv "$DIR/$2.xlsx.tmp" "$DIR/$2.xlsx"
}
fail=()
while read -r id name; do
  [ -z "${id:-}" ] && continue
  if fetch "$id" "$name"; then echo "  ok   $name"; else fail+=("$id $name"); fi
done < "$IDS"
rm -f "$DIR"/*.tmp
for entry in "${fail[@]:-}"; do
  [ -z "$entry" ] && continue
  set -- $entry
  if fetch "$1" "$2"; then echo "  ok   $2 (retry)"; else echo "  FAIL $2"; fi
done
rm -f "$DIR"/*.tmp
ls -1 "$DIR"/*.xlsx | wc -l | xargs echo "area sheets on disk:"

# Also refresh 33kV Interruption source
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
if command -v node >/dev/null 2>&1; then
  node "$SCRIPT_DIR/fetch_33kv_interruptions.js"
fi
