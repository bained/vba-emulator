#!/usr/bin/env bash
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

bash scripts/test.sh > scripts/_verify_suite.txt 2>&1
bash scripts/parse-report.sh >> scripts/_verify_suite.txt 2>&1

{
  echo "===== FINAL VERIFY ====="
  grep -E "test result|ALL TESTS|TESTS FAILED" scripts/_test.log
  echo "===== REAL MODULES ====="
  grep -E "^38 файла|ОБОБЩЕНИЕ" scripts/_parse.txt
  echo "===== GIT ====="
  git status -sb
  git --no-pager log --oneline -1
} >> scripts/_verify_suite.txt 2>&1

echo DONE
