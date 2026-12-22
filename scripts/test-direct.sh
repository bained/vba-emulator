#!/usr/bin/env bash
# Директно пускане на тестовите .exe файлове (заобикаля cargo-redirect блока).
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
out=scripts/_direct.txt
: > "$out"
CARGO="$HOME/.cargo/bin/cargo"

echo "=== compile all tests ===" >> "$out"
"$CARGO" test --no-run >> "$out" 2>&1
echo "rc=$?" >> "$out"
echo >> "$out"

# Най-новият .exe за всеки тест
for name in vba_emulator integration parser_features; do
  bin=$(ls -t target/debug/deps/"$name"-*.exe 2>/dev/null | head -1)
  if [ -z "$bin" ]; then
    bin=$(ls -t target/debug/build/vba-emulator/*/out/"$name"-*.exe 2>/dev/null | head -1)
  fi
  echo "=== $name: $bin ===" >> "$out"
  if [ -n "$bin" ]; then
    timeout 120 "$bin" --test-threads=1 >> "$out" 2>&1
    echo "rc=$?" >> "$out"
  else
    echo "ЛИПСВА бинарник" >> "$out"
  fi
  echo >> "$out"
done

echo "=== РЕЗУЛТАТ ===" >> "$out"
grep -E "^test result" "$out"
