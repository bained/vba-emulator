#!/usr/bin/env bash
# scripts/doc-lint.sh — проверява, че генерираният HTML е валиден
# (без външен валидатор: проверява баланса на таговете и котвите)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator

f=docs/index.html
[ -f "$f" ] || { echo "липсва $f — пусни doc-build.sh"; exit 1; }
out=scripts/_out.doclint.txt
: > "$out"

{
echo "=== 1) ЗАДЪЛЖИТЕЛНИ ЕЛЕМЕНТИ ==="
for pat in '<!DOCTYPE html>' '<html lang="en">' '<meta charset="utf-8">' \
           '<title>' 'styles.css' 'id="top"' '</html>'; do
  if grep -qF "$pat" "$f"; then echo "  OK   $pat"; else echo "  ЛИПСВА $pat"; fi
done

echo
echo "=== 2) БАЛАНС НА ТАГОВЕТЕ ==="
for tag in section div pre table; do
  o=$(grep -o "<$tag[ >]" "$f" | wc -l)
  c=$(grep -o "</$tag>" "$f" | wc -l)
  if [ "$o" = "$c" ]; then echo "  OK   <$tag>: $o отворени, $c затворени"
  else echo "  ГРЕШКА <$tag>: $o отворени, $c затворени"; fi
done

echo
echo "=== 3) ДУБЛИРАНИ id (невалиден HTML) ==="
dups=$(grep -o 'id="[A-Za-z0-9_.-]*"' "$f" | sort | uniq -d)
if [ -z "$dups" ]; then echo "  OK: няма дублирани id"; else echo "  ДУБЛИРАНИ:"; echo "$dups"; fi

echo
echo "=== 4) ВСИЧКИ href="#..." сочат ли към съществуващ id? ==="
anchors=$(grep -oE 'href="#[^"]*"' "$f" | sed 's/^href="#//; s/"$//' | sort -u)
bad=0
for a in $anchors; do
  case "$a" in
    *[!A-Za-z0-9_.-]*) echo "  INVALID ANCHOR (space/special): [$a]"; bad=$((bad + 1)); continue ;;
  esac
  grep -qF "id=\"$a\"" "$f" || { echo "  BROKEN: #$a"; bad=$((bad + 1)); }
done
[ $bad -eq 0 ] && echo "  OK: всички вътрешни линкове работят"

echo
echo "=== 5) СТАТИСТИКА ==="
echo "  размер:      $(wc -c < "$f") байта"
echo "  редове:      $(wc -l < "$f")"
echo "  секции:      $(grep -c '<section' "$f")"
echo "  код блокове: $(grep -c '<pre><code>' "$f")"
echo "  изходи:      $(grep -c '<pre class="out">' "$f")"
echo "  таблици:     $(grep -c '<table>' "$f")"
} >> "$out" 2>&1

cat "$out"
