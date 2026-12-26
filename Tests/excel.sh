#!/bin/bash
# Tests xl against the real Excel, in a new workbook that it closes again. Your own workbooks aren't touched.
XL="${1:-build/xl}"; failed=0
pgrep -f "MacOS/Microsoft Excel$" >/dev/null || { echo "Open Excel first." >&2; exit 1; }
book=$("$XL" new | sed -E 's/^Made (.*)\. It isn.*/\1/')
[ -n "$book" ] || { echo "Couldn't make a workbook." >&2; exit 1; }
trap 'osascript -e "tell application \"Microsoft Excel\" to close workbook \"$book\" saving no" >/dev/null' EXIT
x() { "$XL" "$@" -w "$book" 2>&1; }
is() { # name, expected text, actual text
  if [ "$2" == "$3" ]; then echo "ok    $1"; else echo "FAIL  $1"; echo "  expected: $2"; echo "  got:      $3"; failed=1; fi; }
has() { if [[ "$3" == *"$2"* ]]; then echo "ok    $1"; else echo "FAIL  $1"; echo "  expected to contain: $2"; echo "  got: $3"; failed=1; fi; }
r() { "$XL" read "$@" -w "$book" 2>/dev/null; }
T=$'\t'

printf 'Item\tQty\tTotal\nPens\t12\t=B2*2\nPaper\t3\t=B3*2\n' | x write Sheet1!A1 >/dev/null
is "table" "Item${T}Qty${T}Total
Pens${T}12${T}24
Paper${T}3${T}6" "$(r Sheet1)$(r 'Sheet1!')"
is "formulas" "=B2*2
=B3*2" "$(r Sheet1!C2:C3 --formulas)"
is "whole column" "Item
Pens
Paper" "$(r Sheet1!A:A)"
is "JSON" '{"range":"Sheet1!A2:B2","rows":[["Pens",12]]}' "$(r Sheet1!A2:B2 --json)"

x write Sheet1!E1 "'007" 12% 1/2/2025 '=1/0' 'q"é∑' >/dev/null
is "typed values" "007${T}0.12${T}2025-01-02${T}#DIV/0!${T}\"q\"\"é∑\"" "$(r Sheet1!E1:I1)"
has "errors" "Sheet1!H1${T}#DIV/0!${T}=1/0" "$(x errors)"
has "find" "Sheet1!A3${T}Paper" "$(x find pap)"

x write Sheet1!E1 a b c d e >/dev/null
is "overwritten" "a${T}b${T}c${T}d${T}e" "$(r Sheet1!E1:I1)"
x undo >/dev/null
is "undo values, text and formulas" "007${T}0.12${T}2025-01-02${T}#DIV/0!${T}\"q\"\"é∑\"" "$(r Sheet1!E1:I1)"
is "undo formats" "007,12%,1/2/25" "$(r Sheet1!E1:G1 --text --csv)"
x undo >/dev/null
is "undo to empty" "$T$T$T$T" "$(r Sheet1!E1:I1)"
x write Sheet1!G1 45 >/dev/null
is "undo puts back the number format" "45" "$(r Sheet1!G1 --text)"

x fill Sheet1!D2:D3 '=C2+$B$2' >/dev/null
is "fill moves references" "=C2+\$B\$2
=C3+\$B\$2" "$(r Sheet1!D2:D3 --formulas)"
x clear Sheet1!D:D >/dev/null
is "clear" "$T
$T" "$(r Sheet1!D2:E3)"
x undo >/dev/null
is "undo clear" "36
18" "$(r Sheet1!D2:D3)"

before=$(r Sheet1!A1:D3 --formulas)
has "bad formula in a table is reported" "didn't accept" "$(printf 'x\t=1+\n' | x write Sheet1!A1)"
has "bad fill is reported" "didn't accept" "$(x fill Sheet1!A1:A3 '=1+')"
x undo >/dev/null; x undo >/dev/null
is "nothing lost after bad formulas" "$before" "$(r Sheet1!A1:D3 --formulas)"
has "wrong sheet" "no sheet called \"Nope\"" "$(x write Nope!A1 5)"
has "wrong workbook" "No open workbook" "$("$XL" read A1 -w Nope.xlsx 2>&1)"
is "wrong names changed nothing" "$before" "$(r Sheet1!A1:D3 --formulas)"
x write Sheet1!B2 99 >/dev/null
osascript -e "tell application \"Microsoft Excel\" to set value of range \"B2\" of worksheet \"Sheet1\" of workbook \"$book\" to 5"
has "undo won't replace later work" "changed since" "$(x undo)"
x undo --force >/dev/null
is "forced undo" "12" "$(r Sheet1!B2)"

x sheet add "It's new" >/dev/null
x write "'It''s new'!B2" hello >/dev/null
is "sheet with odd name" "hello" "$(r "'It''s new'!B2")"
has "sheets" "It's new${T}" "$(x sheets)"
has "duplicate sheet" "already a sheet" "$(x sheet add sheet1)"
x sheet rename "It's new" Data >/dev/null
is "rename" "hello" "$(r Data!B2)"
has "format" "Formatted" "$(x format Sheet1!A1:C1 --bold on --fill FFE699 --color 203040 --align center --size 14 --wrap off --width auto)"
has "number format" "Formatted" "$(x format Sheet1!C2:C3 --number '0.00')"
is "number format shows" "24.00" "$(r Sheet1!C2 --text)"
has "no fill" "Formatted" "$(x format Sheet1!A1 --fill none --italic on --width 20)"
for kind in column bar line area pie scatter; do has "chart $kind" "Added" "$(x chart Sheet1!A1:B3 --type $kind --title "Sales" --at F5)"; done
is "chart kinds" "column clustered, bar clustered, line chart, area chart, pie chart, xyscatter" "$(osascript -e "tell application \"Microsoft Excel\"" -e "set o to {}" -e "repeat with i from 1 to 6" -e "set end of o to chart type of chart of chart object i of worksheet \"Sheet1\" of workbook \"$book\"" -e "end repeat" -e "return o" -e "end tell" 2>&1)"
has "select" "Selected Data!B2" "$(x select Data!B2)"
has "status" "Selection  Data!B2" "$("$XL" status)"
seq 1 5000 | awk '{print $1"\tname "$1"\t=D"$1"*2"}' | x write Data!D1 >/dev/null
is "5,000 rows" "5000${T}name 5000${T}10000" "$(r Data!D5000:F5000)"
has "long reads are cut" "first 500 of 5000" "$(x read Data!D:D | tail -1)"
exit $failed
