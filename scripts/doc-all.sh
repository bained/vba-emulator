#!/usr/bin/env bash
# scripts/doc-all.sh — пълна проверка на документацията (build + lint + verify)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator

fail=0

echo "========== 1) BUILD =========="
bash scripts/doc-build.sh || fail=1

echo
echo "========== 2) LINT =========="
bash scripts/doc-lint.sh || fail=1

echo
echo "========== 3) VERIFY (изпълнява всеки пример) =========="
bash scripts/doc-verify.sh || fail=1

echo
if [ $fail -eq 0 ]; then echo "=== ДОКУМЕНТАЦИЯТА Е ЧИСТА ==="; else echo "=== ИМА ПРОБЛЕМИ ==="; fi
exit $fail
