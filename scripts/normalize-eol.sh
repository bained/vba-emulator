#!/usr/bin/env bash
# ============================================================================
# normalize-eol.sh — нормализира CRLF → LF за всички текстови файлове
# Използвай след редактиране от инструмент, който пише CRLF (Windows).
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

count=0
while IFS= read -r f; do
  n=$(perl -ne 'BEGIN{$c=0} $c++ if /\r$/; END{print $c+0}' "$f")
  if [ "$n" -gt 0 ]; then
    sed -i 's/\r$//' "$f"
    printf 'FIXED %5d  %s\n' "$n" "$f"
    count=$((count+1))
  fi
done < <(find src tests examples scripts -type f \( -name '*.rs' -o -name '*.sh' -o -name '*.vba' -o -name '*.toml' -o -name '*.md' \) 2>/dev/null)

for f in .clinerules .gitattributes .gitignore README.md TODO.md HANDOVER.md Cargo.toml; do
  [ -f "$f" ] || continue
  n=$(perl -ne 'BEGIN{$c=0} $c++ if /\r$/; END{print $c+0}' "$f")
  if [ "$n" -gt 0 ]; then
    sed -i 's/\r$//' "$f"
    printf 'FIXED %5d  %s\n' "$n" "$f"
    count=$((count+1))
  fi
done

echo "Normalized $count files"
