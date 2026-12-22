#!/usr/bin/env bash
# ============================================================================
# git-backup.sh — локален git backup на проекта
# Използва -F за многоредово съобщение (виж .clinerules §13.1: -m губи интервали).
# Употреба:  git-backup.sh "feat: my message"
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

if [ -z "${1:-}" ]; then
  echo "Употреба: git-backup.sh \"<commit message>\""
  exit 2
fi

msg_file="._gitmsg.txt"
printf '%s\n' "$1" > "$msg_file"

echo "== статус =="
git status -sb

if ! git rev-parse --git-dir > /dev/null 2>&1; then
  echo "== git init =="
  git init -b main
  git config user.email "dev@vba-emulator.local"
  git config user.name "vba-emulator dev"
fi

git add -A
echo "== add =="
git status -s

echo "== commit =="
git commit -F "$msg_file" || echo "(nothing new to commit)"

echo "== log =="
git --no-pager log --oneline -5

rm -f "$msg_file"
echo "GIT BACKUP OK"
