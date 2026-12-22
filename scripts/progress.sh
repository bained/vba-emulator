#!/usr/bin/env bash
# ============================================================================
# progress.sh — сравнява текущия parse-report с базовата линия
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

echo "== БАЗОВА ЛИНИЯ =="
grep -E '^[0-9]+ файла:' scripts/_baseline/parse.txt 2>/dev/null || echo "(няма baseline)"
echo
echo "== СЕГА =="
grep -E '^[0-9]+ файла:' scripts/_parse.txt 2>/dev/null || echo "(няма текущ отчет)"
echo
echo "== НАПРЕДЪК (OK файлове сега) =="
grep -E ' OK$' scripts/_parse.txt 2>/dev/null | awk '{print $1}' | tr '\n' ' '
echo
echo
echo "== ВСЕ ОЩЕ FAIL =="
grep -E ' FAIL ' scripts/_parse.txt 2>/dev/null | sed 's/  */ /g'
