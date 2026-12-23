#!/usr/bin/env bash
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:/c/Users/nedik/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator

OUT=docs/ai/llms-full.txt

# Order matters: orientation first, then limits, then the groups.
ORDER="
docs/ai/llms.txt
docs/ai/README.md
docs/ai/00-overview.md
docs/ai/01-installation.md
docs/ai/02-cli.md
docs/ai/03-sandbox.md
docs/ai/04-shell.md
docs/ai/05-lint.md
docs/ai/06-objects.md
docs/ai/limits.md
docs/ai/ai-workflow.md
docs/ai/builtins/math/_all.md
docs/ai/builtins/strings/_all.md
docs/ai/builtins/dates/_all.md
docs/ai/builtins/typecheck/_all.md
docs/ai/builtins/arrays/_all.md
docs/ai/builtins/files/_all.md
docs/ai/builtins/misc/_all.md
docs/ai/constants/_all.md
docs/ai/constants/vb-enums.md
docs/ai/constants/vb-msgbox.md
docs/ai/constants/vb-files.md
docs/ai/constants/vb-color.md
docs/ai/constants/vb-date.md
docs/ai/constants/xl-enums.md
docs/ai/syntax/operators/_all.md
docs/ai/syntax/statements/_all.md
docs/ai/syntax/keywords/_all.md
docs/ai/examples/hello.md
docs/ai/examples/csv-processing.md
docs/ai/examples/text-transform.md
docs/ai/examples/date-report.md
docs/ai/examples/dictionary-usage.md
docs/ai/examples/class-module.md
docs/ai/examples/array-sort.md
"

temp=$(mktemp)
{
  echo "vba-emulator 1.0.1 — complete documentation in one file"
  echo "=========================================================="
  echo ""
  echo "Generated from docs/ai/ by scripts/gen-llms-full.sh."
  echo "Do not edit by hand: change the source page instead."
  echo ""
  echo "Every code sample was executed against the binary."
  echo "Source: https://github.com/bained/vba-emulator"
  echo ""
  echo "---"
  echo ""
} > "$temp"

missing=0
for f in $ORDER; do
  if [ ! -f "$f" ]; then echo "MISSING $f" >&2; missing=1; continue; fi
  echo "" >> "$temp"
  echo "" >> "$temp"
  echo "<!-- ===== $f ===== -->" >> "$temp"
  cat "$f" >> "$temp"
done

if [ "$missing" -ne 0 ]; then echo "ABORT: a source page is missing"; exit 1; fi

mv "$temp" "$OUT"

echo "written: $OUT"
echo "  lines: $(wc -l < "$OUT")"
echo "  bytes: $(wc -c < "$OUT")"
echo "  pages: $(echo "$ORDER" | grep -c '\.md')"
