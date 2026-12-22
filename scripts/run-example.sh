#!/usr/bin/env bash
# ============================================================================
# run-example.sh — пуска examples/*.vba през емулатора
# Употреба:  run-example.sh examples/01-basics/matrix_2d.vba [Main]
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

file="${1:?Употреба: run-example.sh <file.vba> [proc]}"
proc="${2:-}"

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

log="scripts/_run.log"
: > "$log"
if [ -n "$proc" ]; then
  "$CARGO" run --quiet -- "$file" "$proc" >> "$log" 2>&1
else
  "$CARGO" run --quiet -- "$file" >> "$log" 2>&1
fi
rc=$?
echo "exit=$rc" >> "$log"
echo "--- $file ---"
cat "$log"
exit $rc
