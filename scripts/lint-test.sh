#!/usr/bin/env bash
# Тества линтера на счупен и чист код.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"
out=scripts/_lint_test.txt
: > "$out"

echo "=== BAD CODE (трябва да намери L1, L2, L3, L4) ===" >> "$out"
"$CARGO" run --quiet -- --lint tests/lint/bad_code.bas >> "$out" 2>&1
echo "exit=$?" >> "$out"
echo >> "$out"

echo "=== GOOD CODE (трябва да е OK) ===" >> "$out"
"$CARGO" run --quiet -- --lint tests/lint/good_code.bas >> "$out" 2>&1
echo "exit=$?" >> "$out"
echo >> "$out"

echo "=== GOOD CODE --strict ===" >> "$out"
"$CARGO" run --quiet -- --lint --strict tests/lint/good_code.bas >> "$out" 2>&1
echo "exit=$?" >> "$out"
echo DONE
