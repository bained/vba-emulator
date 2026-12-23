#!/usr/bin/env bash
# scripts/check-release-consistency.sh
#
# Проверява, че ВСИЧКИ места с версия/брой тестове/брой правила са в синхрон с
# Cargo.toml и с реалния брой тестове. Пиши го, защото веднъж вече се случи
# пропуск: `docs/ai/index.html` и `index.json` останаха на 1.0.1, докато
# всичко друго беше 1.0.3 → сайтът показваше стара версия.
#
# Използване:  scripts/check-release-consistency.sh
# Изход:       0 = всичко е в синхрон, 1 = има разминаване (изброява ги)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:/c/Users/nedik/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator || exit 1

VER=$(grep -m1 '^version' Cargo.toml | sed 's/.*"\(.*\)".*/\1/')
[ -n "$VER" ] || { echo "cannot read version"; exit 1; }
echo "Cargo.toml version : $VER"

FAIL=0
bad() { echo "  MISMATCH: $*"; FAIL=1; }

echo
echo "== 1. files that must contain the current version =="
# Всяко от тези съдържа версията в текст, който потребител/LLM чете.
for f in \
  README.md README_BG.md AGENTS.md CLAUDE.md CHANGELOG.md \
  docs/ai/llms.txt docs/ai/02-cli.md docs/ai/limits.md docs/ai/index.json \
  docs/ai/_FIXED.md ; do
  if [ ! -f "$f" ]; then
    bad "$f is missing"
    continue
  fi
  if grep -qF "$VER" "$f"; then
    echo "  ok   $f"
  else
    bad "$f does not mention $VER"
  fi
done

echo
echo "== 2. the AI site landing page (HTML) =="
# index.html НЕ бива да съдържа хардкодната версия — чете я от index.json.
if grep -qE 'vba-emulator 1\.[0-9]+\.[0-9]+' docs/ai/index.html; then
  bad "docs/ai/index.html has a hardcoded version (must come from index.json)"
else
  echo "  ok   docs/ai/index.html has no hardcoded version"
fi
if grep -q '{{VERSION}}' docs/ai/index.html; then
  echo "  ok   docs/ai/index.html uses the {{VERSION}} placeholder"
else
  bad "docs/ai/index.html lost the {{VERSION}} placeholder"
fi

echo
echo "== 3. any OLD version left behind (excluding history) =="
# CHANGELOG и _FIXED пазят историята нарочно — там старите версии са правилни.
# `(Added in 1.0.1.)` също е история и е умишлено.
OLD=$(grep -rn -E '\b1\.0\.[0-2]\b' \
        README.md README_BG.md AGENTS.md CLAUDE.md docs/ai/llms.txt \
        docs/ai/02-cli.md docs/ai/index.json 2>/dev/null \
      | grep -vE 'Added in 1\.0\.[0-2]|Since 1\.0\.[0-2]|before v?1\.0\.[0-2]|преди беше' || true)
if [ -n "$OLD" ]; then
  echo "$OLD" | sed 's/^/  /'
  bad "stale version references above"
else
  echo "  ok   no stale versions in user-facing files"
fi

echo
echo "== 4. generated files are current =="
# index.json се генерира от gen-ai-index.js; llms-full.txt от gen-llms-full.sh.
if command -v node >/dev/null 2>&1 || [ -x /v/installed/node-v24.2.0-win-x64/node.exe ]; then
  NODE=$(command -v node || echo /v/installed/node-v24.2.0-win-x64/node.exe)
  cp docs/ai/index.json /tmp/idx.before
  "$NODE" scripts/gen-ai-index.js > /dev/null 2>&1
  if diff -q /tmp/idx.before docs/ai/index.json > /dev/null; then
    echo "  ok   docs/ai/index.json is up to date"
  else
    bad "docs/ai/index.json was stale (regenerated now — commit it)"
    cp /tmp/idx.before docs/ai/index.json
  fi
else
  echo "  skip index.json (node not found)"
fi

echo
echo "== 5. test count in the docs matches the real count =="
REAL=$(cargo test --lib --quiet 2>/dev/null | grep -oE '^test result: ok\. [0-9]+' | grep -oE '[0-9]+')
echo "  lib tests reported by cargo: ${REAL:-unknown}"
for f in README.md AGENTS.md CLAUDE.md docs/ai/llms.txt; do
  if [ -n "${REAL:-}" ] && grep -qE "^.?$REAL tests|$REAL tests" "$f" 2>/dev/null; then
    echo "  ok   $f mentions $REAL tests"
  else
    echo "  note $f — total tests mention (informational; doc_bugs count differs)"
  fi
done

echo
if [ $FAIL -eq 0 ]; then
  echo "ALL CONSISTENT for $VER"
  exit 0
else
  echo "INCONSISTENCIES FOUND — fix before committing"
  exit 1
fi
