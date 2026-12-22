#!/usr/bin/env bash
# leak-check.sh — verify that NOTHING from a real client workbook is in git.
# Enforces the data policy described in CONTRIBUTING.md.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
out=scripts/_leak_check.txt
: > "$out"

echo "=== 1) Forbidden file patterns in the GIT INDEX? ===" >> "$out"
BAD=0
# anything tracked that matches a risky pattern
tracked=$(git ls-files)
for pat in "_extracted/" "_svc/" "_xlsm/" ".xlsm" ".xlsb" ".xltm" "vbaProject.bin"; do
  hits=$(printf '%s\n' "$tracked" | grep -F -- "$pat" || true)
  if [ -n "$hits" ]; then
    echo "  LEAK ($pat):" >> "$out"
    printf '%s\n' "$hits" | sed 's/^/      /' >> "$out"
    BAD=1
  fi
done
[ $BAD -eq 0 ] && echo "  CLEAN — no forbidden files in the index" >> "$out"
echo >> "$out"

echo "=== 2) Number of tracked files: $(printf '%s\n' "$tracked" | wc -l) ===" >> "$out"
echo >> "$out"

echo "=== 3) All tracked files (for review) ===" >> "$out"
printf '%s\n' "$tracked" | sed 's/^/  /' >> "$out"
echo >> "$out"

echo "=== 4) Client-specific NAMES inside tracked files? ===" >> "$out"
# We cannot list the names here (that would itself be a leak). Instead we look
# for the *shape* of a leak: absolute developer paths pointing at a workbook.
HITS=$(git grep -Il -E 'vba/[A-Za-z0-9_-]+/v\.?[0-9]|/Desktop/.*\.xlsm|/f/Desktop/.*-.*/' -- . 2>/dev/null || true)
if [ -n "$HITS" ]; then
  echo "  WARNING — hard-coded developer/client paths in:" >> "$out"
  printf '%s\n' "$HITS" | sed 's/^/      /' >> "$out"
else
  echo "  CLEAN — no hard-coded client paths in tracked files" >> "$out"
fi
echo >> "$out"

echo "=== RESULT ===" >> "$out"
if [ $BAD -eq 0 ]; then
  echo "  ✅ БЕЗОПАСНО ЗА ПУБЛИКУВАНЕ" >> "$out"
else
  echo "  ❌ СТОП — има изтичане, поправи преди push!" >> "$out"
fi
echo DONE
