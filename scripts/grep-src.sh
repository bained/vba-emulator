#!/usr/bin/env bash
# ============================================================================
# grep-src.sh — търси шаблон в src/ (с номера на редове)
# Употреба: grep-src.sh <pattern> [glob]     → scripts/_grep.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

pat="${1:?Употреба: grep-src.sh <pattern> [glob]}"
glob="${2:-*.rs}"
out="scripts/_grep.txt"

find src examples tests -name "$glob" -type f 2>/dev/null | while read -r f; do
  grep -n "$pat" "$f" | sed "s|^|$f:|"
done > "$out"

echo "OK: $out ($(wc -l < "$out") реда)"
