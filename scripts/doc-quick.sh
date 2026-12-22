#!/usr/bin/env bash
# scripts/doc-quick.sh — само "PASS: N FAIL: M" от doc-verify (един ред)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator

bash scripts/doc-verify.sh > /dev/null 2>&1
echo "exit=$?"
tail -2 scripts/_out.docverify.txt
