#!/usr/bin/env bash
# scripts/svc-parse.sh — run parse_report over extracted modules and group
# the errors by kind.
#
# Usage:  svc-parse.sh [<dir>]        (default: scripts/_svc)
# Output: scripts/_parse.txt
#
# ⚠️ scripts/_svc is NOT in git (real client code). Extract it with:
#    cargo run --example dump_xlsm -- <file.xlsm> --extract-all scripts/_svc
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

dir="${1:-scripts/_svc}"
out="scripts/_parse.txt"

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

if [ ! -d "$dir" ]; then
  echo "ЛИПСВА $dir — извлечи модулите първо (виж коментара в началото)" > "$out"
  exit 1
fi

"$CARGO" run --quiet --example parse_report -- "$dir" > "$out" 2>&1
echo "exit=$? → $out"
grep 'файла:' "$out"
grep -E '^\[' "$out" || true
