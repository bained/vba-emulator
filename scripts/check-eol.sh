#!/usr/bin/env bash
# ============================================================================
# check-eol.sh — проверка за CRLF в текстови файлове (perl, точен метод)
# Виж .clinerules §13.11 (grep дава фалшиви положителни в MSYS).
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator || { echo "FAIL: cd"; exit 1; }

bad=0
while IFS= read -r f; do
  n=$(perl -ne 'BEGIN{$c=0} $c++ if /\r$/; END{print $c+0}' "$f")
  if [ "$n" -gt 0 ]; then
    printf 'CRLF  %5d  %s\n' "$n" "$f"
    bad=$((bad+1))
  fi
done < <(find src tests examples scripts -type f \( -name '*.rs' -o -name '*.sh' -o -name '*.vba' -o -name '*.toml' -o -name '*.md' \) 2>/dev/null)

# Освен това проверяваме .clinerules, .gitattributes, .gitignore, README.md
for f in .clinerules .gitattributes .gitignore README.md TODO.md HANDOVER.md Cargo.toml; do
  [ -f "$f" ] || continue
  n=$(perl -ne 'BEGIN{$c=0} $c++ if /\r$/; END{print $c+0}' "$f")
  if [ "$n" -gt 0 ]; then
    printf 'CRLF  %5d  %s\n' "$n" "$f"
    bad=$((bad+1))
  fi
done

if [ "$bad" -eq 0 ]; then
  echo "OK: всички файлове са LF"
  exit 0
else
  echo "FAIL: $bad файла с CRLF"
  exit 1
fi
