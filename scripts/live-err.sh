#!/usr/bin/env bash
# Пуска ProbeErr в емулатора (с таймаут) — проверка за висящ цикъл.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
out=tests/excel_live/actual/emu_err.txt
mkdir -p tests/excel_live/actual
timeout 20 "$HOME/.cargo/bin/cargo" run --quiet -- tests/excel_live/ProbeErr.bas RunProbe > "$out" 2>&1
rc=$?
if [ $rc -eq 124 ]; then echo "!!! HANG (timeout)" >> "$out"; fi
echo "=== rc=$rc ($(wc -l < "$out") реда) ==="
grep -c "@" "$out" || true
if [ $rc -ne 0 ] && [ $rc -ne 124 ]; then tail -5 "$out"; fi
