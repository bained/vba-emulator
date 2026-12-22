#!/usr/bin/env bash
# ============================================================================
# extract-real.sh — extract ALL modules from a real .xlsm into
#   scripts/_extracted/<Name>.<bas|cls|frm>
# Output: scripts/_extract.log (file list + line counts)
#
# Usage:  extract-real.sh <file.xlsm>        (or set VBA_XLSM=<path>)
#
# DATA POLICY: never commit the extracted source. `scripts/_extracted/` is
# gitignored for exactly that reason (see CONTRIBUTING.md).
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

xlsm="${1:-${VBA_XLSM:-}}"
if [ -z "$xlsm" ]; then
  echo "Usage: extract-real.sh <file.xlsm>"
  echo "       (or set VBA_XLSM=/path/to/book.xlsm)"
  exit 2
fi
outdir="scripts/_extracted"
log="scripts/_extract.log"

if [ ! -f "$xlsm" ]; then
  echo "MISSING file: $xlsm" > "$log"
  exit 1
fi

rm -rf "$outdir"
mkdir -p "$outdir"

# NOTE: the FILE is the FIRST argument, flags come after.
"$CARGO" run --quiet --example dump_xlsm -- "$xlsm" --extract-all "$outdir" > "$log" 2>&1
rc=$?
echo "exit=$rc" >> "$log"
echo "---- files ----" >> "$log"
( cd "$outdir" && wc -l * 2>/dev/null | sort -k2 ) >> "$log" 2>&1
echo "OK: $log (exit=$rc)"
