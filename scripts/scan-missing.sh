#!/usr/bin/env bash
# ============================================================================
# scan-missing.sh — намира липсващите в парсера конструкции в извлечените
# модули (scripts/_extracted). Изход: scripts/_missing.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

dir="${1:-scripts/_extracted}"
out="scripts/_missing.txt"

if [ ! -d "$dir" ]; then
  echo "ЛИПСВА $dir — пусни scripts/extract-real.sh" > "$out"
  exit 1
fi

"$CARGO" run --quiet --example scan_missing -- "$dir" > "$out" 2>&1
echo "exit=$? → $out"
