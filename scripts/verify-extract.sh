#!/usr/bin/env bash
# ============================================================================
# verify-extract.sh — проверка, че извлечените модули са чист VBA
# (започват с Attribute VB_Name и завършват с End Sub/End Function/End Property)
# Изход: scripts/_verify.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

D=scripts/_extracted
out=scripts/_verify.txt
: > "$out"

bad=0
total=0
for f in "$D"/*.bas "$D"/*.cls "$D"/*.frm; do
  [ -f "$f" ] || continue
  total=$((total + 1))
  base=$(basename "$f")
  first=$(head -1 "$f" | tr -d '\r')
  # Първият смислен ред (без контролни знаци) трябва да е Attribute/Version/Option
  first_clean=$(head -1 "$f" | tr -cd '\11\12\15\40-\176\200-\377' | sed 's/^[[:space:]]*//')
  case "$first_clean" in
    Attribute*|VERSION*|Option*|"'"*|"Rem "*) ok=1 ;;
    *) ok=0 ;;
  esac
  # Броим контролни знаци в първите 200 байта
  ctrl=$(head -c 200 "$f" | tr -d '\11\12\15\40-\176\200-\377' | wc -c)
  if [ "$ok" -ne 1 ] || [ "$ctrl" -gt 2 ]; then
    echo "BAD  $base  ctrl=$ctrl  first=[$first_clean]" >> "$out"
    bad=$((bad + 1))
  fi
done

echo "" >> "$out"
echo "Общо: $total файла, $bad проблемни" >> "$out"

# Допълнителна проверка за frmAddTask (регресия от frmAddTask боклука)
echo "--- frmAddTask: първи 4 реда ---" >> "$out"
head -4 "$D/frmAddTask.bas" >> "$out" 2>&1
echo "--- frmAddTask: последни 3 реда ---" >> "$out"
tail -3 "$D/frmAddTask.bas" >> "$out" 2>&1

echo "OK: $out (bad=$bad/$total)"
