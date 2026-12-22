#!/usr/bin/env bash
# ============================================================================
# cleanup-tmp.sh — трие временни диагностични скриптове и логове
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

rm -f scripts/bisect-tests.sh scripts/find-hang.sh
rm -f scripts/dbg-cls.sh scripts/drop-temp-file.sh scripts/show-api.sh
rm -f scripts/_half.log scripts/_alllist.txt scripts/_bisect.log scripts/_one.log scripts/_full.log
rm -f scripts/_t.log scripts/_testone.log scripts/_run.log scripts/_cls.log scripts/_q.log scripts/_b.log scripts/_st.txt
rm -f scripts/_example.xlsx scripts/_api.txt scripts/_fetch.log scripts/_o.txt scripts/_g.txt scripts/_f.txt scripts/_r.txt scripts/_s.txt scripts/_st2.txt
echo "cleanup done"
ls scripts
