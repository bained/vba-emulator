#!/usr/bin/env bash
# Пуска произволен probe в емулатора (с таймаут) — за диагностика.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
f="${1:?Употреба: live-emu.sh <file.bas> [proc]}"
proc="${2:-RunProbe}"
out="tests/excel_live/actual/emu_$(basename "$f" .bas).txt"
mkdir -p tests/excel_live/actual
timeout 25 "$HOME/.cargo/bin/cargo" run --quiet -- "$f" "$proc" > "$out" 2>&1
rc=$?
[ $rc -eq 124 ] && echo "!!! HANG (timeout)" >> "$out"
echo "rc=$rc, $(grep -c '@' "$out" || true) реда @, файл: $out"
if [ $rc -ne 0 ]; then tail -8 "$out"; fi
