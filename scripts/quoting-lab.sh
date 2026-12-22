#!/usr/bin/env bash
# ============================================================================
# quoting-lab.sh — тестов стенд за кавички, пътища, heredoc, PATH, exit codes
# Разположение: scripts/quoting-lab.sh  (в репото, за да се пуска при нужда)
# Проект: vba-emulator (Rust VBA интерпретатор)
# ============================================================================
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail

pass=0; fail=0
check() {
  if [ "$2" = "$3" ]; then
    printf 'PASS  %s\n' "$1"; pass=$((pass+1))
  else
    printf 'FAIL  %s\n      exp=[%s]\n      act=[%s]\n' "$1" "$2" "$3"; fail=$((fail+1))
  fi
}

echo "=== B: кавички ==="
check "B1 single"         'a b c'    "$(printf '%s' 'a b c')"
check "B2 double"         'a b c'    "$(printf '%s' "a b c")"
check "B3 escaped dq"     'say "hi"' "$(printf '%s' "say \"hi\"")"
check "B4 apostrophe"     "it's ok"  "$(printf '%s' "it's ok")"
check "B5 colon msg"      "chore: scaffold project with deps" "$(printf '%s' 'chore: scaffold project with deps')"
check "B6 parens msg"     "fix(ui): null guard"   "$(printf '%s' 'fix(ui): null guard')"
check "B7 dollar single"  '$5 $(cmd)'             "$(printf '%s' '$5 $(cmd)')"
check "B8 dollar double"  'value=1'               "$(v=1; printf '%s' "value=$v")"
check "B9 meta chars"     'a | b && c; d'         "$(printf '%s' 'a | b && c; d')"
check "B10 cyrillic"      'трак ▸ 100%'           "$(printf '%s' 'трак ▸ 100%')"

echo
echo "=== D: heredoc ==="
d1="$(cat <<'EOF'
<div class="a">it's "quoted" & <b>x</b></div>
EOF
)"
check "D1 html quoted heredoc" '<div class="a">it'"'"'s "quoted" & <b>x</b></div>' "$d1"

d2="$(cat <<'EOF'
{"a": "x y", "b": [1, 2]}
EOF
)"
check "D2 json heredoc" '{"a": "x y", "b": [1, 2]}' "$d2"

d3="$(cat <<'EOF'
{{#items}}<li>{{name}}</li>{{/items}}
EOF
)"
check "D3 mustache braces" '{{#items}}<li>{{name}}</li>{{/items}}' "$d3"

NAME=world
d4="$(cat <<EOF
hello $NAME
EOF
)"
check "D4 unquoted expands" 'hello world' "$d4"

echo
echo "=== E: пътища с интервали и Unicode ==="
d="/tmp/_q lab_тест"
rm -rf "$d"; mkdir -p "$d"
check "E1 mkdir unicode+space" 'ok' "$([ -d "$d" ] && echo ok || echo fail)"
f="$d/име с интервал.txt"
printf '%s' 'съдържание' > "$f"
check "E2 read unicode file" 'съдържание' "$(cat "$f")"
rm -rf "$d"

echo
echo "=== F: exit codes ==="
true;  r1=$?
false; r2=$?
check "F1 true=0"  '0' "$r1"
check "F2 false=1" '1' "$r2"

echo
echo "=== I: инструменти в PATH ==="
for t in cat rm mkdir sed grep awk perl git file; do
  if command -v "$t" > /dev/null 2>&1; then printf 'PASS  I %s\n' "$t"; pass=$((pass+1))
  else printf 'FAIL  I %s MISSING\n' "$t"; fail=$((fail+1)); fi
done

echo
printf '=== TOTAL: %d PASS, %d FAIL ===\n' "$pass" "$fail"
[ "$fail" -eq 0 ] && exit 0 || exit 1
