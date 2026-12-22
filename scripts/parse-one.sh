#!/usr/bin/env bash
# ============================================================================
# parse-one.sh — парсва ЕДИН модул и показва точния ред при грешка
# Употреба: parse-one.sh <file>       (изход → scripts/_one.txt)
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

f="${1:?Употреба: parse-one.sh <file>}"
out="scripts/_one.txt"

"$CARGO" run --quiet --example parse_one -- "$f" > "$out" 2>&1
echo "exit=$? → $out"
