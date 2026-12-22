#!/usr/bin/env bash
# Финална проверка преди commit: тестове + линтер демо + leak check.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
out=scripts/_final_lint.txt
: > "$out"

{
echo "=== 1. BUILD (all targets) ==="
$HOME/.cargo/bin/cargo build --all-targets 2>&1 | tail -3
echo "build rc=$?"

echo
echo "=== 2. TESTS ==="
$HOME/.cargo/bin/cargo test --quiet 2>&1 | grep -E 'test result|^error|failures:' | head -10

echo
echo "=== 3. LINT демо (счупен код) ==="
./target/debug/vba-emulator.exe --lint tests/lint/bad_code.bas
echo "bad code exit=$?"

echo
echo "=== 4. LINT демо (чист код) ==="
./target/debug/vba-emulator.exe --lint tests/lint/good_code.bas
echo "good code exit=$?"

echo
echo "=== 5. LEAK CHECK ==="
bash scripts/leak-check.sh 2>&1 | tail -8
} >> "$out" 2>&1
echo DONE
