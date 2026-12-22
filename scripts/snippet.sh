#!/usr/bin/env bash
# ============================================================================
# snippet.sh — показва конкретни редове от извлечените модули (за анализа)
# Изход: scripts/_snip.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

#!/usr/bin/env bash
# ============================================================================
# snippet.sh — конкретни проверки на извлечените модули (за анализа)
# Изход: scripts/_snip.txt
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

D=scripts/_extracted
out=scripts/_snip.txt
: > "$out"

echo "----- modUsers.bas : редове с въпросителни -----" >> "$out"
grep -n '?' "$D/modUsers.bas" | head -10 >> "$out" 2>&1
echo >> "$out"

echo "----- hexdump на първия такъв ред -----" >> "$out"
line=$(grep -n '?' "$D/modUsers.bas" | head -1 | cut -d: -f1)
sed -n "${line}p" "$D/modUsers.bas" | head -c 200 | od -An -tx1 -c | head -12 >> "$out" 2>&1
echo >> "$out"

echo "----- PROJECT stream: Codepage -----" >> "$out"
grep -n -i 'codepage' scripts/_extract.log >> "$out" 2>&1
echo >> "$out"

echo "----- cp1251 тест: 0xC0..0xFF → кирилица -----" >> "$out"
# какво би дал cp1251 за байт 0xC0
printf '\xC0\xE8' | iconv -f CP1251 -t UTF-8 2>&1 >> "$out"
echo >> "$out"

echo "OK: $out"
