#!/usr/bin/env bash
# scripts/status.sh — снимка на проекта: git, файлове, скриптове, TODO.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1
OUT=scripts/_status.txt
: > "$OUT"

{
echo "===== GIT STATUS ====="
git status -sb 2>&1
echo
echo "===== GIT LOG (10) ====="
git --no-pager log --oneline -10 2>&1
echo
echo "===== SCRIPTS ====="
ls -1 scripts/*.sh 2>&1
echo
echo "===== EXAMPLES ====="
ls -1 examples 2>&1
echo
echo "===== SRC TREE ====="
find src -name '*.rs' -printf '%p %s\n' 2>&1 | sort
echo
echo "===== TODO: незавършени редове ====="
grep -n '^\- \[ \]' TODO.md 2>&1
echo
echo "===== TODO: заглавия на секции ====="
grep -n '^##' TODO.md 2>&1
echo
echo "===== TODO: последните 60 реда ====="
tail -60 TODO.md 2>&1
} >> "$OUT" 2>&1

echo "OK: $OUT"
