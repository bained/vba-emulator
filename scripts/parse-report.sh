#!/usr/bin/env bash
# ============================================================================
# parse-report.sh — пуска извлечените модули (scripts/_extracted) през
# парсера на емулатора и групира грешките по вид.
# Изход: scripts/_parse.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

dir="${1:-scripts/_extracted}"
out="scripts/_parse.txt"

if [ ! -d "$dir" ]; then
  echo "ЛИПСВА директория $dir — пусни първо scripts/extract-real.sh" > "$out"
  exit 1
fi

"$CARGO" run --quiet --example parse_report -- "$dir" > "$out" 2>&1
echo "exit=$?"
