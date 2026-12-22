#!/usr/bin/env bash
# ============================================================================
# baseline.sh — снима БАЗОВАТА линия преди промени по парсера.
# Копира _parse.txt и _missing.txt в scripts/_baseline/
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

mkdir -p scripts/_baseline
cp scripts/_parse.txt scripts/_baseline/parse.txt 2>/dev/null
cp scripts/_missing.txt scripts/_baseline/missing.txt 2>/dev/null

echo "== baseline =="
grep -E '^[0-9]+ файла:' scripts/_baseline/parse.txt 2>/dev/null
echo "== текущо =="
grep -E '^[0-9]+ файла:' scripts/_parse.txt 2>/dev/null
