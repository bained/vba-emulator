#!/usr/bin/env bash
# ============================================================================
# test.sh — build + lib tests + integration tests (single-threaded)
# Логът се пише във файл, за да се чете спокойно с read_files.
# Употреба:  test.sh            (всичко)
#            test.sh lib        (само lib)
#            test.sh integ      (само integration)
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
export RUST_BACKTRACE=1
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

what="${1:-all}"
log="scripts/_test.log"
: > "$log"

run() {
  echo "== $1 ==" >> "$log"
  shift
  "$@" >> "$log" 2>&1
  rc=$?
  echo "exit=$rc" >> "$log"
  return $rc
}

# Намеря скорошния тестов бинарник (за да пускаме директно, без `cargo test`
# — при redirect на stdout към файл от този терминал `cargo test` понякога
# блокира, докато директното пускане на .exe е надеждно).
#
# ВАЖНО: `ls -t` може да върне и СТАР дубликат със същото име от друга
# hash-папка (или 0-байтов артефакт). Затова:
#   1) вземаме само съществуващи, ненулеви файлове;
#   2) намираме първия, който НАИСТИНА съдържа тестове (`--list` > 0).
find_bin() {
  local name="$1"
  for f in $(ls -t target/debug/build/vba-emulator/*/out/"$name"-*.exe 2>/dev/null); do
    [ -s "$f" ] || continue
    if "$f" --list 2>/dev/null | grep -q ": test$"; then
      echo "$f"
      return 0
    fi
  done
  echo ""
}

fail=0

if [ "$what" = "all" ] || [ "$what" = "lib" ]; then
  run "BUILD" "$CARGO" build
  [ $? -eq 0 ] || fail=1
  echo "== LIB TESTS ==" >> "$log"
  "$CARGO" test --lib --no-run >> "$log" 2>&1
  libbin=$(find_bin vba_emulator)
  if [ -n "$libbin" ]; then
    "$libbin" >> "$log" 2>&1
    rc=$?
  else
    "$CARGO" test --lib >> "$log" 2>&1
    rc=$?
  fi
  echo "exit=$rc" >> "$log"
  [ $rc -eq 0 ] || fail=1
fi

if [ "$what" = "all" ] || [ "$what" = "integ" ]; then
  echo "== INTEGRATION TESTS ==" >> "$log"
  "$CARGO" test --test integration --no-run >> "$log" 2>&1
  intbin=$(find_bin integration)
  if [ -n "$intbin" ]; then
    "$intbin" --test-threads=1 >> "$log" 2>&1
    rc=$?
  else
    "$CARGO" test --test integration -- --test-threads=1 >> "$log" 2>&1
    rc=$?
  fi
  echo "exit=$rc" >> "$log"
  [ $rc -eq 0 ] || fail=1

  echo "== PARSER FEATURES TESTS ==" >> "$log"
  "$CARGO" test --test parser_features --no-run >> "$log" 2>&1
  pbin=$(find_bin parser_features)
  if [ -n "$pbin" ]; then
    "$pbin" --test-threads=1 >> "$log" 2>&1
    rc=$?
  else
    "$CARGO" test --test parser_features -- --test-threads=1 >> "$log" 2>&1
    rc=$?
  fi
  echo "exit=$rc" >> "$log"
  [ $rc -eq 0 ] || fail=1
fi

echo "===== SUMMARY ====="
grep -E "^(test result|error\[|error:|warning:)" "$log" || true
if [ $fail -ne 0 ]; then
  echo "TESTS FAILED — виж $log"
  exit 1
fi
echo "ALL TESTS OK"
