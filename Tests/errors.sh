#!/bin/bash
# Reads many blocks full of errors, because an unsafe read can crash Excel. Save your work first. Uses its own workbook.
XL="${1:-build/xl}"
pid() { pgrep -f "MacOS/Microsoft Excel$"; }
start=$(pid); [ -n "$start" ] || { echo "Open Excel first." >&2; exit 1; }
book=$("$XL" new | sed -E 's/^Made (.*)\. It isn.*/\1/'); [ -n "$book" ] || exit 1
trap 'osascript -e "tell application \"Microsoft Excel\" to close workbook \"$book\" saving no" >/dev/null 2>&1' EXIT
wrong=0
for seed in $(seq "${2:-12}"); do
  # every cell's expected value is known from how it was made
  awk -v seed="$seed" -v out="${TMPDIR:-/tmp}/xl-want.$$" 'BEGIN { srand(seed); OFS="\t"; every = (seed % 4) * 12 + 2
    for (r = 1; r <= 40; r++) { line = ""; want = ""
      for (c = 1; c <= 8; c++) { k = int(rand() * every); n = int(rand() * 1000)
        if (k == 0) { m = int(rand() * 4); f = m == 0 ? "=1/0" : m == 1 ? "=NA()" : m == 2 ? "=NOPE(1)" : "#N/A"; v = m == 0 ? "#DIV/0!" : m == 2 ? "#NAME?" : "#N/A" }
        else if (k == 1) { f = "=" n "/8"; v = n / 8 } else if (k == 2) { f = ""; v = "" } else if (k == 3) { f = "text " n; v = f } else { f = n; v = n }
        line = line (c > 1 ? OFS : "") f; want = want (c > 1 ? OFS : "") v }
      print line; print want > out } }' | "$XL" write Sheet1!B3 -w "$book" >/dev/null || { echo "FAIL  write $seed"; wrong=1; }
  "$XL" read Sheet1!B3:I42 -w "$book" 2>/dev/null | diff -q - "${TMPDIR:-/tmp}/xl-want.$$" >/dev/null || { echo "FAIL  table $seed read back differently"; wrong=1; }
  rm -f "${TMPDIR:-/tmp}/xl-want.$$"
  [ "$(pid)" == "$start" ] || { echo "FAIL  Excel crashed at table $seed"; exit 1; }
done
[ $wrong == 0 ] && echo "ok    tables with errors read correctly, and Excel kept running"
exit $wrong
