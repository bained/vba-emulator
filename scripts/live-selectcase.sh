#!/usr/bin/env bash
# live-selectcase.sh — пуска ProbeSelectCase.bas в реален Excel И в емулатора,
# после сравнява ред по ред.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

act=tests/excel_live/actual
mkdir -p "$act"
rep="$act/REPORT_selectcase.txt"
: > "$rep"

bin=target/debug/vba-emulator.exe
if [ ! -x "$bin" ]; then
  echo "няма $bin — build първо" > "$rep"
  exit 1
fi

# --- 1. Емулаторът ---
emu="$act/emu_selectcase.txt"
"$bin" tests/excel_live/ProbeSelectCase.bas RunProbe > "$emu" 2>&1
echo "емулатор exit=$?" >> "$rep"
echo "емулатор редове: $(wc -l < "$emu")" >> "$rep"

# --- 2. Реален Excel (виж excel-func.ps1) ---
xl="$act/excel_selectcase.txt"
echo "чакаме Excel..." >> "$rep"
powershell -NoProfile -ExecutionPolicy Bypass \
  -File scripts/excel-func.ps1 \
  -BasFile "$(pwd -W 2>/dev/null || pwd)/tests/excel_live/ProbeSelectCase.bas" \
  -Func RunProbe \
  -OutFile "$(pwd -W 2>/dev/null || pwd)/tests/excel_live/actual/excel_selectcase.txt" \
  > "$act/_sc_run.log" 2>&1
echo "Excel скрипт exit=$?" >> "$rep"

if [ ! -f "$xl" ]; then
  echo "!!! Excel не произведе $xl" >> "$rep"
  cat "$act/_sc_run.log" >> "$rep"
  exit 1
fi

# --- 3. Нормализираме и сравняваме ---
# Excel връща CRLF, емулаторът LF → махаме \r и празните редове.
norm() { tr -d '\r' < "$1" | sed -e 's/[[:space:]]*$//' | grep -v '^$'; }

norm "$xl"  > "$act/_sc_xl.txt"
norm "$emu" > "$act/_sc_emu.txt"

{
  echo
  echo "=============================="
  echo "СРАВНЕНИЕ"
  echo "=============================="
  echo "Excel редове:    $(wc -l < "$act/_sc_xl.txt")"
  echo "Емулатор редове: $(wc -l < "$act/_sc_emu.txt")"
  echo
  echo "--- РАЗЛИКИ (Excel < | емулатор >) ---"
  diff -y --width=170 "$act/_sc_xl.txt" "$act/_sc_emu.txt" | grep -E '\||<$|>$' || echo "НЯМА РАЗЛИКИ"
  echo
  echo "--- Excel изход ---"
  cat "$act/_sc_xl.txt"
} >> "$rep" 2>&1

echo "REPORT: $rep"
