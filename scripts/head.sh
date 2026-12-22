#!/usr/bin/env bash
# ============================================================================
# head.sh — показва диапазон редове от файл по НОМЕР (за четене без read_files)
# Употреба: head.sh <file> <start> <end>   → scripts/_head.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

f="${1:?Употреба: head.sh <file> <start> <end>}"
s="${2:-1}"
e="${3:-9999}"
out="scripts/_head.txt"

echo "=== $f : $s-$e ===" > "$out"
sed -n "${s},${e}p" "$f" | cat -n >> "$out"
echo "OK: $out"
