#!/usr/bin/env bash
# scripts/real-project.sh — парсва ЦЯЛ реален проект и показва обобщение.
#
# Входната точка за работа по нов реален проект (корпоративен .xlsm,
# клиентска книга, ...). Стъпките са в правилен ред — това е редът, който свърши
# работа през 2026-12-21 (виж HANDOVER §0.0000001):
#
#   1. извличане от .xlsm (ако dir липсва)
#   2. parse_report → обобщение по групи грешки
#   3. за всеки FAIL: точен ред чрез parse_one
#
# Употреба:  real-project.sh <dir> [<file.xlsm>]
#   real-project.sh scripts/_svc
#   real-project.sh scripts/_svc path/to/book.xlsm     (извлича, ако dir липсва)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

dir="${1:?Употреба: real-project.sh <dir> [<file.xlsm>]}"
xlsm="${2:-}"

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

out=scripts/_out.project.txt
: > "$out"

# 1) Извличане (само ако имаме .xlsm и няма dir)
if [ ! -d "$dir" ]; then
  if [ -z "$xlsm" ] || [ ! -f "$xlsm" ]; then
    echo "ЛИПСВА $dir, а няма и .xlsm за извличане." | tee -a "$out"
    exit 1
  fi
  echo "== ИЗВЛИЧАНЕ от $xlsm → $dir" | tee -a "$out"
  # ВАЖНО: ФАЙЛЪТ е ПЪРВИ аргумент, флаговете после.
  "$CARGO" run --quiet --example dump_xlsm -- "$xlsm" --extract-all "$dir" >> "$out" 2>&1
  echo "  извлечен: $(ls -1 "$dir" | wc -l) файла" | tee -a "$out"
fi

# 2) Парсване на всичко
echo | tee -a "$out"
echo "== PARSE REPORT ==" | tee -a "$out"
"$CARGO" run --quiet --example parse_report -- "$dir" > scripts/_parse.txt 2>&1
grep 'файла:' scripts/_parse.txt | tee -a "$out"
sed -n '/== ГРУПИ ГРЕШКИ/,$p' scripts/_parse.txt | tee -a "$out"

# 3) Точен ред за всеки FAIL
fails=$(grep ' FAIL ' scripts/_parse.txt | awk '{print $1}' || true)
if [ -n "$fails" ]; then
  echo | tee -a "$out"
  echo "== ТОЧНИ РЕДОВЕ НА ГРЕШКИТЕ ==" | tee -a "$out"
  for name in $fails; do
    f="$dir/$name"
    [ -f "$f" ] || continue
    echo | tee -a "$out"
    echo "--- $name ---" | tee -a "$out"
    "$CARGO" run --quiet --example parse_one -- "$f" 2>&1 | head -12 | tee -a "$out"
  done
fi

echo | tee -a "$out"
if grep -q 'OK, 0 FAIL' scripts/_parse.txt; then
  echo "=== ВСИЧКИ МОДУЛИ ПАРСВАТ ===" | tee -a "$out"
else
  echo "=== ИМА ГРЕШКИ — започни с първия FAIL (scripts/svc-one.sh <file>) ===" | tee -a "$out"
fi
