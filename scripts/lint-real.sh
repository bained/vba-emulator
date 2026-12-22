#!/usr/bin/env bash
# Пуска линтера върху всички реални модули — проверка за фалшиви положителни.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"
out=scripts/_lint_real.txt
: > "$out"

"$CARGO" build --quiet >> "$out" 2>&1
bin=target/debug/vba-emulator.exe

total=0; clean=0; with_issues=0
declare -A codes

for f in scripts/_extracted/*; do
  [ -f "$f" ] || continue
  total=$((total+1))
  res=$("$bin" --lint "$f" 2>&1)
  if echo "$res" | grep -q '^OK'; then
    clean=$((clean+1))
  else
    with_issues=$((with_issues+1))
    echo "--- $(basename "$f") ---" >> "$out"
    echo "$res" >> "$out"
    # броим кодовете
    for c in $(echo "$res" | grep -oE 'L[0-9]+' | sort -u); do
      codes[$c]=$(( ${codes[$c]:-0} + 1 ))
    done
  fi
done

{
  echo
  echo "=========================================="
  echo "ОБОБЩЕНИЕ (линтер върху $total реални модула)"
  echo "=========================================="
  echo "чисти (OK):        $clean"
  echo "с проблеми:        $with_issues"
  echo
  echo "по код:"
  for c in "${!codes[@]}"; do
    echo "  $c: ${codes[$c]} модула"
  done | sort
} | tee -a "$out"
echo DONE
