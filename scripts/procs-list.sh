#!/usr/bin/env bash
# Изброява процедурите в реален модул + първите им редове.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
mod="${1:-scripts/_extracted/modFunctions.bas}"
out=scripts/_procs_list.txt
{
  echo "=== $mod ($(wc -l < "$mod") реда) ==="
  grep -nE '^(Public |Private )?(Function|Sub) ' "$mod" || echo "(няма)"
} > "$out" 2>&1
echo DONE
