#!/usr/bin/env bash
# scripts/excel-probe.sh <file.bas> <PublicSubName>
#
# Runs a VBA module against **real Excel** (via COM) and prints the values it
# wrote. This is how "does Excel do this too?" is settled - the only reliable
# answer when the emulator and a report disagree.
#
#   scripts/excel-probe.sh my.bas ProbeIt
#
# The module writes its results to a text file next to the workbook:
#
#   Set ts = CreateObject("Scripting.FileSystemObject") _
#       .CreateTextFile(ThisWorkbook.Path & "\_probe.txt", True)
#   ts.WriteLine "answer=" & something
#   ts.Close
#
# Two lessons are baked in, each costing real time:
#
#   1. VBA escapes a quote by DOUBLING it (`""`), never with a backslash.
#      A stray `\"` is "Compile error: Syntax error" for the whole procedure.
#   2. Excel shows a compile error as a MODAL dialog, which blocks
#      `Excel.Run` forever - the script would hang with no output. So Excel
#      is killed before and after, and a missing result file is reported as
#      "probably a compile error" instead of silence.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd "$(dirname "$0")/.." || exit 1

BAS="${1:?usage: excel-probe.sh <file.bas> <PublicSubName>}"
SUB="${2:?usage: excel-probe.sh <file.bas> <PublicSubName>}"
[ -f "$BAS" ] || { echo "no such file: $BAS"; exit 1; }

WORK=$(cd "$(dirname "$BAS")" && pwd)
BASE=$(basename "$BAS" .bas)
RESULT="$WORK/_probe-$BASE.txt"
BOOK="$WORK/_probe-$BASE.xlsm"
rm -f "$RESULT" "$BOOK"

WBASE="$(cygpath -w "$WORK")"

/c/Windows/system32/WindowsPowerShell/v1.0/powershell.exe -NoProfile -Command "
\$ErrorActionPreference = 'Continue'
Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
Start-Sleep -Milliseconds 500
\$xl = New-Object -ComObject Excel.Application
\$xl.Visible = \$false
\$xl.DisplayAlerts = \$false
try {
  \$wb = \$xl.Workbooks.Add()
  \$wb.SaveAs((Join-Path '$WBASE' '_probe-$BASE.xlsm'), 52)
  \$wb.VBProject.VBComponents.Import((Join-Path '$WBASE' '$(basename "$BAS")')) | Out-Null
  \$xl.Run('$SUB')
  Start-Sleep -Milliseconds 300
} catch { Write-Output ('ERROR: ' + \$_.Exception.Message) }
finally {
  try { \$wb.Close(\$false) } catch {}
  try { \$xl.Quit() } catch {}
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject(\$xl) | Out-Null
  Get-Process EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force
}
" 2>&1

if [ -f "$RESULT" ]; then
  cat "$RESULT"
else
  echo "(no result file - Excel most likely showed a compile-error dialog)"
  echo "  check that strings use doubled quotes (\"\" not \\\") in $BAS"
fi

rm -f "$BOOK"
