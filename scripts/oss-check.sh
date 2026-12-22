#!/usr/bin/env bash
# scripts/oss-check.sh — готов ли е проектът за публично репо?
#
# Проверява: задължителни файлове, лиценз, изтекли клиентски имена,
# английски на user-facing места, сборка + тестове.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"
fail=0

echo "== 1) ЗАДЪЛЖИТЕЛНИ ФАЙЛОВЕ =="
for f in LICENSE README.md README_BG.md CONTRIBUTING.md .gitignore .gitattributes Cargo.toml; do
  if [ -f "$f" ]; then echo "  OK   $f"; else echo "  ЛИПСВА $f"; fail=1; fi
done

echo
echo "== 2) ЛИЦЕНЗ В Cargo.toml =="
grep -q '^license = ' Cargo.toml && echo "  OK: $(grep '^license' Cargo.toml)" || { echo "  ЛИПСВА"; fail=1; }

echo
echo "== 3) ЛОШИ ВРЪЗКИ КЪМ ВЪНШНИ ПРОЕКТИ (tracked файлове) =="
# Проверяваме САМО за признаци на теч: имена на клиенти/проекти и твърдо
# зададени пътища. Списъкът с шаблони НЕ се пази в репото (иначе сам би бил
# теч) — идва от scripts/.oss-patterns (gitignored) или от env променлива.
PATTERNS_FILE="scripts/.oss-patterns"
if [ -f "$PATTERNS_FILE" ]; then
  pats=$(cat "$PATTERNS_FILE")
else
  pats="${OSS_LEAK_PATTERNS:-}"
fi
if [ -z "${pats:-}" ]; then
  echo "  (няма $PATTERNS_FILE и OSS_LEAK_PATTERNS — само generic проверка)"
  leak=$(git ls-files \
          | xargs grep -lE 'xlsm="?(/f/|[A-Za-z]:)' 2>/dev/null || true)
else
  leak=$(git ls-files \
          | grep -vE '^HANDOVER\.md$|^TODO\.md$|^scripts/_|^scripts/oss-check\.sh$|^scripts/leak-check\.sh$' \
          | xargs grep -lniE "$pats" 2>/dev/null || true)
fi
if [ -n "$leak" ]; then
  echo "  НАМЕРЕНО:"
  echo "$leak" | sed 's/^/    /'
  fail=1
else
  echo "  чисто"
fi

echo
echo "== 4) USER-FACING СТРИНГОВЕ НА КИРИЛИЦА В main.rs? =="
n=$(grep -cP 'eprintln!\("[^"]*[\x{0400}-\x{04FF}]' src/main.rs 2>/dev/null) || n=0
n=${n:-0}
if [ "$n" = "0" ]; then
  echo "  OK: CLI е на английски"
else
  echo "  ЛИПСВА ПРЕВОД: $n стринга"
  fail=1
fi

echo
echo "== 4b) BG СЪОБЩЕНИЯ В src/ (всички, без коментари) =="
# Всяка кирилица ИЗВЪН коментар е съобщение, което потребителят вижда.
# Изключенията са СЪЗНАТЕЛНИ и са само тестове на ДЕКОДИРАНЕТО:
#   - codepage.rs / xlsx.rs декодират CP1251 текст от реален .xlsm
#     (вход/изход на кодек, не съобщение за потребителя)
bg=$(grep -rnP '"[^"]*[\x{0400}-\x{04FF}]' src/ 2>/dev/null \
      | grep -vP ':\d+:\s*//' \
      | grep -v 'codepage.rs' \
      | grep -v 'excel/xlsx.rs' \
      || true)
if [ -n "$bg" ]; then
  echo "  НАМЕРЕНО:"
  printf '%s\n' "$bg" | head -12 | sed 's/^/    /'
  echo "  (общо $(printf '%s\n' "$bg" | wc -l) реда)"
  fail=1
else
  echo "  OK: всички user-facing съобщения са на английски"
fi

echo
echo "== 5) README е на английски? =="
# Позволен е САМО един ред с кирилица: линкът към българската версия.
# Всяка друга кирилица в README е текст, който чужд читател не може да чете.
bad=$(grep -nP '[\x{0400}-\x{04FF}]' README.md | grep -v 'README_BG.md' || true)
if [ -n "$bad" ]; then
  echo "  ВНИМАНИЕ: README.md съдържа кирилица извън линка към README_BG.md:"
  printf '%s\n' "$bad" | head -3 | sed 's/^/    /'
  fail=1
else
  echo "  OK: README.md е на английски (само линкът към README_BG.md е на кирилица)"
fi


echo
echo "== 6) BUILD + TEST =="
"$CARGO" build --all-targets > scripts/_out.oss_build.txt 2>&1
brc=$?
echo "  build exit=$brc"
[ $brc -eq 0 ] || fail=1

"$CARGO" test > scripts/_out.oss_test.txt 2>&1
trc=$?
echo "  test exit=$trc"
grep -E '^test result' scripts/_out.oss_test.txt | sed 's/^/  /'

echo
if [ $fail -eq 0 ]; then echo "=== ГОТОВО ЗА ПУБЛИКУВАНЕ ==="; else echo "=== ИМА ПРОБЛЕМИ ==="; fi
exit $fail
