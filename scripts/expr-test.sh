#!/usr/bin/env bash
# ============================================================================
# expr-test.sh — парсва малък израз/процедура и показва AST или грешка
# Употреба: expr-test.sh '<vba source>'    → scripts/_expr.txt
#   (за многoредов: expr-test.sh @'...'@ не работи в bash → ползвай $'a\nb')
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

out="scripts/_expr.txt"
[ $# -ge 1 ] || { echo "Употреба: expr-test.sh '<vba source>'" > "$out"; exit 2; }

mkdir -p scripts/_tmp
f="scripts/_tmp/_expr.vba"
# Първият аргумент може да съдържа \n — интерпретираме ги.
printf '%b\n' "$1" > "$f"

echo "=== source ===" > "$out"
cat "$f" >> "$out"
echo "=== parse ===" >> "$out"

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"
"$CARGO" run --quiet --example parse_one -- "$f" >> "$out" 2>&1
echo "OK: $out"
