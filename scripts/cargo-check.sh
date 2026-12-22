#!/usr/bin/env bash
# ============================================================================
# cargo-check.sh — build + test + clippy + fmt за vba-emulator
# Изходът се пише в scripts/_out.cargo-check.log (MSYS правило: не /tmp).
# Ако cargo не е в PATH (Windows инсталатор без refresh) — ползва ~/.cargo/bin.
# ============================================================================
export PATH="$HOME/.cargo/bin:/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export RUST_BACKTRACE=1
export CARGO_TERM_COLOR=never
set -uo pipefail

if ! command -v cargo > /dev/null 2>&1; then
  echo "FAIL: cargo не е в PATH и не е в \$HOME/.cargo/bin"
  exit 1
fi

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }
log="scripts/_out.cargo-check.log"
: > "$log"

step() { echo "== $1 =="; echo "== $1 ==" >> "$log"; }
fail() { echo "FAIL: $1 (виж $log)"; exit 1; }

step "cargo fmt --check"
if cargo fmt --check >> "$log" 2>&1; then
  echo "fmt: OK"
else
  echo "WARN: fmt различия (не е фатално)"
fi

step "cargo build --locked"
cargo build --locked >> "$log" 2>&1 || fail "cargo build"

step "cargo test --locked (lib)"
cargo test --locked --lib >> "$log" 2>&1 || fail "cargo test --lib"

step "cargo test --locked (integration, single-threaded)"
cargo test --locked --test integration -- --test-threads=1 >> "$log" 2>&1 || fail "cargo test --test integration"
tail -3 "$log"

step "cargo clippy (informative)"
if cargo clippy --locked --all-targets -- -D warnings >> "$log" 2>&1; then
  echo "clippy: OK"
else
  echo "clippy: предупреждения (виж $log)"
fi

echo "ALL OK (build + test)"
exit 0
