#!/usr/bin/env bash
# scripts/check.sh — ПЪЛЕН пре-commit контрол (един ред, всичко).
#
#   1) build --all-targets   (ВАЖНО: строи и тестовите бинари — `cargo test`
#                             сам не ги строи, ако предишен build е прекъснат)
#   2) всички тестове
#   3) the 47 extracted modules, if present (scripts/_svc)
#   4) cargo fmt --check
#   5) EOL/кодировка на променените файлове (.clinerules §7.1)
#
# Употреба:  check.sh
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"
fail=0

echo "== 1) BUILD --all-targets =="
"$CARGO" build --all-targets > scripts/_out.build.txt 2>&1
rc=$?
echo "exit=$rc"
[ $rc -eq 0 ] || { grep -E '^error' scripts/_out.build.txt | head -20; fail=1; }

echo
echo "== 2) TEST =="
"$CARGO" test > scripts/_out.test.txt 2>&1
trc=$?
grep -E 'test result' scripts/_out.test.txt
echo "failed=$(grep -cE '^test .* FAILED' scripts/_out.test.txt) exit=$trc"
[ $trc -eq 0 ] || { grep -E '^test .* FAILED' scripts/_out.test.txt; fail=1; }

echo
echo "== 3) EXTRACTED MODULES (ако има) =="
if [ -d scripts/_svc ]; then
  "$CARGO" run --quiet --example parse_report -- scripts/_svc > scripts/_parse.txt 2>&1
  grep 'файла:' scripts/_parse.txt
  grep -q 'OK, 0 FAIL' scripts/_parse.txt || { echo "НЕ ВСИЧКИ ПАРСВАТ"; fail=1; }
else
  echo "  (няма scripts/_svc — пропускам)"
fi

echo
echo "== 4) FMT =="
"$CARGO" fmt --check > scripts/_out.fmt.txt 2>&1
frc=$?
echo "exit=$frc (0 = чист)"
[ $frc -eq 0 ] || { head -10 scripts/_out.fmt.txt; fail=1; }

echo
echo "== 5) EOL / КОДИРОВКА на променените файлове =="
changed=$(git status -s | awk '{print $2}' | grep -E '\.(rs|md|sh|vba|toml)$' || true)
bad=0
for f in $changed; do
  [ -f "$f" ] || continue
  crlf=$(perl -ne '$c++ if /\r$/; END{print $c+0}' "$f")
  [ "$crlf" = "0" ] || { echo "  CRLF: $f ($crlf реда) → sed -i 's/\r\$//' \"$f\""; bad=1; }
  iconv -f UTF-8 -t UTF-8 "$f" > /dev/null 2>&1 || { echo "  ГРЕШНА КОДИРОВКА: $f"; bad=1; }
done
[ $bad -eq 0 ] && echo "  OK: UTF-8 + LF" || fail=1

echo
echo "== 6) OSS ГОТОВНОСТ (лиценз, изтекли клиентски имена, английски CLI) =="
bash scripts/oss-check.sh > scripts/_out.oss.txt 2>&1
orc=$?
grep -E 'ГОТОВО|ИМА ПРОБЛЕМИ|НАМЕРЕНО|ЛИПСВА' scripts/_out.oss.txt | sed 's/^/  /'
[ $orc -eq 0 ] || fail=1

echo
echo "== 7) ДОКУМЕНТАЦИЯ (котви/линкове + изпълними примери) =="
# Защо точно това: 2026-12-22 бъг в doc-build.sh слагаше `-->` в href, но
# проверката в doc-lint.sh го пропускаше (regex-ът спираше на интервала).
# Резултат: ВСИЧКИ линкове в лявото меню бяха счупени, а всичко „минаваше“.
# Сега тези две проверки са част от check.sh.
if [ -f docs/index.html ]; then
  bash scripts/doc-lint.sh > scripts/_out.dl_check.txt 2>&1
  dlrc=$?
  grep -E '^  (OK|ЛИПСВА|ГРЕШКА|ЧУПЕН|НЕВАЛИДНА|ДУБЛИРАН)' scripts/_out.dl_check.txt | sed 's/^/  /'
  [ $dlrc -eq 0 ] || { echo "  FAIL: doc-lint"; fail=1; }

  # Твърда защита: нито един href не бива да съдържа '-->'
  if grep -oE 'href="#[^"]*"' docs/index.html | grep -q -- '-->'; then
    echo "  FAIL: href съдържа '-->' (менюто е счупено)"
    fail=1
  else
    echo "  OK: няма счупени href (без '-->')"
  fi

  bash scripts/doc-verify.sh > scripts/_out.dv_check.txt 2>&1
  vrc=$?
  sed -n 's/^  \(PASS\|FAIL\):/  пример \1:/p' scripts/_out.dv_check.txt | tr '\n' ' ' | sed 's/^/ /'
  echo
  [ $vrc -eq 0 ] || { echo "  FAIL: doc-verify"; fail=1; }
else
  echo "  (няма docs/index.html — пропуснато)"
fi

echo
if [ $fail -eq 0 ]; then echo "=== ВСИЧКО ОК — готово за commit ==="; else echo "=== ИМА ПРОБЛЕМ ==="; fi
exit $fail
