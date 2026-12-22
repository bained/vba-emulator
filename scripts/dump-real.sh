#!/usr/bin/env bash
# ============================================================================
# dump-real.sh — dump the source of one module from a real .xlsm
# Usage:  dump-real.sh <file.xlsm> <ModuleName>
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

xlsm="${1:?Usage: dump-real.sh <file.xlsm> <ModuleName>}"
mod="${2:?Usage: dump-real.sh <file.xlsm> <ModuleName>}"

"$CARGO" run --quiet --example dump_xlsm -- "$xlsm" --dump "$mod" 2>/dev/null \
  | awk '/^=== '"$mod"' /{flag=1} flag' > scripts/_vba.txt
echo "output:"
head -50 scripts/_vba.txt
