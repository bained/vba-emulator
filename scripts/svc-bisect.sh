#!/usr/bin/env bash
# scripts/svc-bisect.sh — BISECT a real module.
#
# Why it exists: while debugging a large production module the minimal test
# cases PASSED, so the problem had to be the CONTEXT of the real file. This
# script cuts the file by procedures (`End Sub/Function/Property`) and runs
# each prefix through the parser; the first prefix that fails points at the
# offending procedure.
#
# Usage:  svc-bisect.sh <file.bas|.cls>
# Output: scripts/_out.bisect.txt
#
# ⚠️ Ползва ПАРСЕРА (parse_one), НЕ `--lint`. Линтерът дава L2 за имена от
#    ДРУГИ модули и би объркал бисекцията.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

f="${1:?Употреба: svc-bisect.sh <file>}"
out=scripts/_out.bisect.txt
tmp=scripts/_bisect_prefix.vba

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

parse_ok() {
  "$CARGO" run --quiet --example parse_one -- "$1" 2>&1 | grep -q '^OK:'
}

total=$(wc -l < "$f")
{
  echo "ФАЙЛ: $f ($total реда)"
  echo

  # Балансирани краища на процедури.
  ends=$(grep -nE '^[[:space:]]*End (Sub|Function|Property)[[:space:]]*$' "$f" | cut -d: -f1)

  prev_ok=0
  for e in $ends; do
    head -n "$e" "$f" > "$tmp"
    if parse_ok "$tmp"; then
      prev_ok=$e
    else
      echo "ПЪРВИ ГРЯМ: префиксът до ред $e вече не се парсва."
      echo "  последен ОК префикс: ред $prev_ok"
      echo
      echo "--- редове $((prev_ok + 1))..$e (виновната процедура) ---"
      awk -v a="$((prev_ok + 1))" -v b="$e" 'NR>=a && NR<=b {printf "%5d| %s\n", NR, $0}' "$f"
      echo
      echo "--- точна грешка ---"
      "$CARGO" run --quiet --example parse_one -- "$tmp" 2>&1 | head -40
      exit 0
    fi
  done
  echo "Целият файл се парсва ($total реда) — няма грешка?"
} > "$out" 2>&1

cat "$out"
