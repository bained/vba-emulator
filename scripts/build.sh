#!/usr/bin/env bash
# ============================================================================
# build.sh — бърз build с лог (за проверка след редакция)
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

"$CARGO" build 2>&1 | tee scripts/_build.log | grep -E '^(error|warning)' || true
rc=${PIPESTATUS[0]}
echo "build exit=$rc"
exit $rc
