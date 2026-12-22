#!/usr/bin/env bash
# scripts/svc-one.sh — парсва ЕДИН модул и показва ТОЧНИЯ ред/токен при грешка.
#
# Употреба:  svc-one.sh <file.bas|.cls>
# Изход:     scripts/_one.txt
#
# Редът се вади от `VbaError::token` (0-базиран индекс на токен) — точният,
# поправен през 2026-12-21 начин (off-by-one + `locate()`).
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

f="${1:?Употреба: svc-one.sh <file>}"
out="scripts/_one.txt"

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

"$CARGO" run --quiet --example parse_one -- "$f" > "$out" 2>&1
echo "exit=$? → $out"
cat "$out"
