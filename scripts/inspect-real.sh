#!/usr/bin/env bash
# ============================================================================
# inspect-real.sh — pass extra flags to dump_xlsm for a real workbook
# Usage:  inspect-real.sh <file.xlsm> [flags...]
#
# DATA POLICY: the output is written to an ignored file; never commit it.
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

xlsm="${1:-${VBA_XLSM:-}}"
if [ -z "$xlsm" ]; then
  echo "Usage: inspect-real.sh <file.xlsm> [flags...]"
  exit 2
fi
shift || true
out="scripts/_real.txt"

"$CARGO" run --quiet --example dump_xlsm -- "$xlsm" "$@" > "$out" 2>&1
echo "exit=$? → $out"
