#!/usr/bin/env bash
# ============================================================================
# quoting-lab-git.sh — git операции с многослойни съобщения (кавички, #, $, ;)
# Проект: vba-emulator (Rust VBA интерпретатор)
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

lab="/f/Desktop/tmp/programming/vba/_quoting_git_lab"
rm -rf "$lab"; mkdir -p "$lab"; cd "$lab"
git init -q -b main
git config user.email "lab@test.local"
git config user.name "Quoting Lab"

pass=0; fail=0
check() {
  if [ "$2" = "$3" ]; then printf 'PASS  %s\n' "$1"; pass=$((pass+1))
  else printf 'FAIL  %s\n      exp=[%s]\n      act=[%s]\n' "$1" "$2" "$3"; fail=$((fail+1)); fi
}

echo "=== G: git commit съобщения ==="

printf 'a' > f1; git add f1
git commit -q -m "oneword"
check "G1 simple" 'oneword' "$(git log -1 --pretty=%s)"

printf 'b' > f2; git add f2
git commit -q -m 'chore: scaffold project with pinned dependencies'
check "G2 spaces+colon" 'chore: scaffold project with pinned dependencies' "$(git log -1 --pretty=%s)"

printf 'c' > f3; git add f3
git commit -q -m 'fix(ui): guard null refs; closes #12'
check "G3 parens+hash+semicolon" 'fix(ui): guard null refs; closes #12' "$(git log -1 --pretty=%s)"

printf 'd' > f4; git add f4
cat > /tmp/lab_msg.txt <<'EOF'
feat(timeline): add keyframe drag

- supports snapping to fps grid
- keeps selection after reorder
- refs: #42, $HOME literal, "quotes" 'apostrophes' `backticks`
EOF
git commit -q -F /tmp/lab_msg.txt
check "G4 -F subject" 'feat(timeline): add keyframe drag' "$(git log -1 --pretty=%s)"
check "G4 -F bullet1" '- supports snapping to fps grid' "$(git log -1 --pretty=%B | sed -n '3p')"
check "G4 -F specials" "- refs: #42, \$HOME literal, \"quotes\" 'apostrophes' \`backticks\`" "$(git log -1 --pretty=%B | sed -n '5p')"

printf 'e' > f5; git add f5
git commit -q -m "docs: don't break it's quoting"
check "G5 apostrophes" "docs: don't break it's quoting" "$(git log -1 --pretty=%s)"

printf 'f' > f6; git add f6
git commit -q -m 'feat: cyrillic съобщение тест'
check "G6 cyrillic msg" 'feat: cyrillic съобщение тест' "$(git log -1 --pretty=%s)"

echo
echo "=== H: Unicode име на файл ==="
printf 'x' > 'файл с интервал.txt'
git add 'файл с интервал.txt'
git commit -q -m 'chore: unicode filename'
check "H1 unicode tracked" 'файл с интервал.txt' "$(git -c core.quotepath=false ls-files | grep 'файл')"

echo
echo "=== J: неприятни имена (интервали, кавички, скоби) ==="
printf 'y' > 'file with space (v2).txt'
git add 'file with space (v2).txt'
git commit -q -m 'chore: awkward filename'
check "J1 awkward name tracked" 'file with space (v2).txt' "$(git -c core.quotepath=false ls-files | grep 'v2')"

echo
printf '=== TOTAL: %d PASS, %d FAIL ===\n' "$pass" "$fail"
cd /f/Desktop/tmp/programming/vba/VBA_emulator
rm -rf "$lab" /tmp/lab_msg.txt
[ "$fail" -eq 0 ] && exit 0 || exit 1
