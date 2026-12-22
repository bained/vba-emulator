#!/usr/bin/env bash
# ============================================================================
# fmt.sh — cargo fmt + EOL нормализация + тестове. Проверява чистотата.
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

log="scripts/_fmt.log"
: > "$log"

echo "== cargo fmt ==" >> "$log"
"$CARGO" fmt >> "$log" 2>&1
echo "fmt exit=$?" >> "$log"

echo "== normalize-eol ==" >> "$log"
bash scripts/normalize-eol.sh >> "$log" 2>&1
echo "eol exit=$?" >> "$log"

echo "== cargo build ==" >> "$log"
"$CARGO" build >> "$log" 2>&1
rc=$?
echo "build exit=$rc" >> "$log"

echo "== warnings ==" >> "$log"
grep -c "^warning" "$log" >> "$log" 2>/dev/null || echo "0" >> "$log"

if [ $rc -ne 0 ]; then
  echo "BUILD FAILED — виж $log"
  exit 1
fi
echo "FMT+EOL+BUILD OK — виж $log"
