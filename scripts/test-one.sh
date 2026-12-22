#!/usr/bin/env bash
# ============================================================================
# test-one.sh — пуска един интеграционен тест (напр. err_raise_and_clear)
# Употреба:  test-one.sh err_clear
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

filter="${1:-}"
log="scripts/_testone.log"
: > "$log"

echo "== integration filter=$filter ==" >> "$log"
"$CARGO" test --test integration -- --test-threads=1 --nocapture "$filter" >> "$log" 2>&1
rc=$?
echo "exit=$rc" >> "$log"
grep -E "test result|running|panicked|FAILED" "$log" || true
exit $rc
