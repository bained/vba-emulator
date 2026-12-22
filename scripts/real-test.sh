#!/usr/bin/env bash
# Пълен реален тест: зарежда РЕАЛЕН модул + harness и вика функциите.
#
# Употреба: real-test.sh [<модул.bas|модул.cls>] [<harness.vba>]
#
# За `.cls` файлове:
#   * махаме `Attribute VB_Name` (извлеченият от VBAProject.bin код няма
#     `VERSION` ред)
#   * добавяме `VERSION 1.0 CLASS` в началото, за да го разпознаем като клас
#     (парсерът проверява точно този ред — виж `Module.is_class`)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

mod="${1:-scripts/_extracted/modFunctions.bas}"
harness="${2:-tests/real/func_smoke.vba}"
out=scripts/_real_test.txt
combined=scripts/_real_test_combined.vba

is_cls=0
case "$mod" in
  *.cls) is_cls=1 ;;
esac

{
  if [ "$is_cls" -eq 1 ]; then
    grep -q 'VERSION 1\.0 CLASS' "$mod" || echo 'VERSION 1.0 CLASS'
    # `Attribute VB_Name = "..."` е ЗАДЪЛЖИТЕЛЕН за клас (парсерът го иска,
    # виж `клас без Attribute VB_Name`). Запазваме САМО него.
    grep -E '^Attribute VB_Name' "$mod" || true
    # Всички останали `Attribute` редове махаме.
    grep -v '^Attribute ' "$mod"
  else
    grep -v '^Attribute ' "$mod"
  fi
  echo
  cat "$harness"
} > "$combined"

bin=target/debug/vba-emulator.exe
[ -x "$bin" ] || { echo "няма $bin — build първо" > "$out"; exit 1; }

{
  echo "=== МОДУЛ: $mod ==="
  echo "=== HARNESS: $harness ==="
  echo "=== ТИП: $( [ $is_cls -eq 1 ] && echo 'клас (.cls)' || echo 'модул (.bas)' ) ==="
  echo "=== ОБЕДИНЕН: $(wc -l < "$combined") реда ==="
  echo
  echo "--- LINT ---"
  "$bin" --lint "$combined" 2>&1
  echo "lint exit=$?"
  echo
  echo "--- RUN Main ---"
  "$bin" "$combined" Main 2>&1
  echo "run exit=$?"
} > "$out" 2>&1
echo DONE
