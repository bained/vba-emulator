#!/usr/bin/env bash
# Пълен live тест: емулатор + Excel + diff
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

mkdir -p tests/excel_live/actual
emu=tests/excel_live/actual/emulator.txt
xl=tests/excel_live/actual/excel.txt
rep=tests/excel_live/actual/REPORT.txt

echo "== 1) емулатор =="
"$HOME/.cargo/bin/cargo" run --quiet -- tests/excel_live/LiveTest.bas RunAll > "$emu" 2>&1
echo "emulator exit=$? ($(wc -l < "$emu") реда)"

if [ ! -f "$xl" ]; then
  echo "ЛИПСВА $xl — пусни scripts/excel-run.ps1 първо"
  exit 1
fi

echo "== 2) сравнение =="
# Excel пише CRLF, емулаторът — LF. Нормализираме, иначе 0 съвпадения.
tr -d '\r' < "$emu" | sed 's/[[:space:]]*$//' | grep -v '^$' > "$emu.all"
tr -d '\r' < "$xl"  | sed 's/[[:space:]]*$//' | grep -v '^$' > "$xl.all"

# `@known` редове са СЪЗНАТЕЛНИ разлики (напр. Long vs Integer) — отчитаме ги
# отделно, за да не замъгляват истинските бъгове.
grep -v '^@known' "$emu.all" > "$emu.norm"
grep -v '^@known' "$xl.all" > "$xl.norm"

: > "$rep"
{
  echo "================================================================"
  echo " LIVE TEST: VBA emulator  vs  real Excel"
  echo "================================================================"
  echo
  same=$(comm -12 <(sort "$emu.norm") <(sort "$xl.norm") | wc -l)
  only_emu=$(comm -23 <(sort "$emu.norm") <(sort "$xl.norm") | wc -l)
  only_xl=$(comm -13 <(sort "$emu.norm") <(sort "$xl.norm") | wc -l)
  total=$(( same + only_emu + only_xl ))
  known=$(grep -c '^@known' "$emu.all" || true)
  echo "общо уникални редове:  $total  (+$known @known, изключени)"
  echo "СЪВПАДАЩИ:             $same"
  echo "само в ЕМУЛАТОРА:      $only_emu"
  echo "само в EXCEL:          $only_xl"
  if [ $total -gt 0 ]; then
    echo "съвпадение:            $(( same * 100 / total ))%"
  fi
  echo
  if [ $(( only_emu + only_xl )) -eq 0 ]; then
    echo "✅ ПЪЛНО СЪВПАДЕНИЕ (без @known редовете)"
  else
    echo "--- само в ЕМУЛАТОРА (Excel дава друго/нищо) ---"
    comm -23 <(sort "$emu.norm") <(sort "$xl.norm") | sed 's/^/  EMU: /'
    echo
    echo "--- само в EXCEL (емулаторът дава друго/нищо) ---"
    comm -13 <(sort "$emu.norm") <(sort "$xl.norm") | sed 's/^/  XL : /'
  fi
  echo
  echo "--- @known (съзнателни разлики: Long vs Integer) ---"
  grep '^@known' "$emu.all" | sed 's/^/  EMU: /'
} >> "$rep" 2>&1

grep -E "СЪВПАДАЩИ|само в|съвпадение|ПЪЛНО" "$rep"
echo
echo "пълен отчет: $rep"
