#!/usr/bin/env bash
# временно: показва само имената на падналите тестове
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
out="scripts/_fail.txt"
: > "$out"
grep -n "panicked at" scripts/_test.log | cut -c1-200 >> "$out"
echo "--- failures block ---" >> "$out"
sed -n '/^failures:$/,/^$/p' scripts/_test.log | head -20 >> "$out"
echo "--- assertion ---" >> "$out"
grep -n -A3 "assertion" scripts/_test.log | cut -c1-300 | head -20 >> "$out"
echo done
