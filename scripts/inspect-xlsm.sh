#!/usr/bin/env bash
# ============================================================================
# inspect-xlsm.sh — look inside the ZIP structure of an .xlsm file
# .xlsm is a ZIP container; the VBA code is in xl/vbaProject.bin (OLE compound)
# Uses PowerShell Expand-Archive (unzip is missing in Git Bash on Windows).
#
# Usage:  inspect-xlsm.sh <file.xlsm>
#
# DATA POLICY: output goes into scripts/_xlsm/ which is gitignored.
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

xlsm="${1:-${VBA_XLSM:-}}"
if [ -z "$xlsm" ]; then
  echo "Usage: inspect-xlsm.sh <file.xlsm>"
  exit 2
fi
[ -f "$xlsm" ] || { echo "FAIL: $xlsm does not exist"; exit 1; }

out="$(pwd)/scripts/_xlsm"
rm -rf "$out"; mkdir -p "$out"
dest="$out/unzipped"
# PowerShell needs Windows paths.
win_zip=$(cygpath -w "$out/pkg.zip")
win_out=$(cygpath -w "$dest")

cp "$xlsm" "$out/pkg.zip"

echo "== expand-archive (powershell) =="
powershell.exe -NoProfile -Command "Expand-Archive -Force -LiteralPath '$win_zip' -DestinationPath '$win_out'" >> "$out/expand.log" 2>&1

echo
echo "== files =="
find "$dest" -type f | sort | head -120

echo
echo "== vbaProject.bin =="
ls -la "$dest/xl/vbaProject.bin" 2>/dev/null || echo "(no vbaProject.bin)"

echo
echo "== workbook rels =="
[ -f "$dest/xl/_rels/workbook.xml.rels" ] && head -60 "$dest/xl/_rels/workbook.xml.rels" || echo "(no rels)"
