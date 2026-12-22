#!/usr/bin/env bash
# ============================================================================
# diagnose-real.sh — diagnose one module from a real .xlsm
# Usage:  diagnose-real.sh <file.xlsm> <ModuleName>   (output → scripts/_diag.txt)
#
# DATA POLICY: output goes to an ignored file; never commit it.
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

xlsm="${1:?Usage: diagnose-real.sh <file.xlsm> <ModuleName>}"
mod="${2:?Usage: diagnose-real.sh <file.xlsm> <ModuleName>}"
out="scripts/_diag.txt"

"$CARGO" run --quiet --example dump_xlsm -- "$xlsm" --diagnose "$mod" > "$out" 2>&1
echo "exit=$? → $out"
