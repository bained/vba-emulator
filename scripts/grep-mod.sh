#!/usr/bin/env bash
# ============================================================================
# grep-mod.sh — търси шаблон в извлечените модули с номера на редове
# Употреба: grep-mod.sh <pattern> [file-pattern]   → scripts/_grep.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

pat="${1:?Употреба: grep-mod.sh <pattern> [file-pattern]}"
files="${2:-*}"
out="scripts/_grep.txt"

: > "$out"
for f in scripts/_extracted/$files; do
  [ -f "$f" ] || continue
  grep -n -i "$pat" "$f" | head -20 | sed "s|^|$(basename "$f"):|" >> "$out"
done
echo "OK: $out ($(wc -l < "$out") реда)"
