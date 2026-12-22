#!/usr/bin/env bash
# ============================================================================
# bootstrap.sh — еднократна подготовка на средата за vba-emulator
# Инсталира rustup компоненти (clippy, rustfmt) ако липсват.
# ============================================================================
export PATH="$HOME/.cargo/bin:/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

if ! command -v cargo > /dev/null 2>&1; then
  echo "FAIL: cargo не е инсталиран. Инсталирай Rust: https://rustup.rs/"
  exit 1
fi

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

echo "== версии =="
cargo --version
rustc --version

echo "== rustup компоненти =="
if command -v rustup > /dev/null 2>&1; then
  rustup component add clippy rustfmt 2>&1 | tail -2
else
  echo "rustup не е налично — clippy/rustfmt са опционални"
fi

echo "== git конфигурация (само локално) =="
git config core.quotepath false
git config i18n.commitEncoding utf-8
git config i18n.logOutputEncoding utf-8

echo "== cargo fetch (кешира crates) =="
cargo fetch 2>&1 | tail -5

echo "BOOTSTRAP OK"
