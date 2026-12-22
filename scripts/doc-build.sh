#!/usr/bin/env bash
# scripts/doc-build.sh — събира docs/sections/ → docs/index.html
#
# Защо генератор, а не един ръчно писан файл:
#   * 90+ секции, всяка в собствен файл → редакцията е малка и безопасна
#   * редът идва от docs/toc.txt (единственото място за навигация)
#   * НАВИГАЦИЯТА СЕ СГЛОБЯВА ОТ САМИТЕ СЕКЦИИ (meta коментар в началото)
#   * проверява, че всяка котва от индекса съществува
#
# Метаданни в началото на всяка секция (един ред):
#   <!-- meta: group=Functions | name=Abs | anchor=fn-abs -->
#
# Употреба: doc-build.sh [--check]     (--check само проверява, не пише)
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator

check_only=0
[ "${1:-}" = "--check" ] && check_only=1

toc=docs/toc.txt
out=docs/index.html
tmp=docs/_build.tmp.html
fail=0

[ -f "$toc" ] || { echo "липсва $toc"; exit 1; }

# ---------------------------------------------------------------------------
# 1) Секции от toc.txt съществуват?
# ---------------------------------------------------------------------------
echo "== 1) секции от toc.txt =="
missing=0
count=0
while IFS='|' read -r kind id file; do
  case "$kind" in ''|\#*) continue;; esac
  # Нормализираме CRLF (редакторът на Windows пише \r\n; иначе file="x.html\r"
  # и [ -f ] не го намира).
  file=$(printf '%s' "$file" | tr -d '\r')
  f="docs/sections/$file"
  count=$((count + 1))
  if [ ! -f "$f" ]; then
    echo "  ЛИПСВА: $f"
    missing=$((missing + 1))
  fi
done < "$toc"
echo "  секции: $count, липсващи: $missing"
[ $missing -eq 0 ] || fail=1

# ---------------------------------------------------------------------------
# 2) Котви от индекса съществуват?
# ---------------------------------------------------------------------------
echo
echo "== 2) котви в индекса =="
idx=docs/sections/00-index.html
if [ -f "$idx" ]; then
  # Само котви към секции (fn-*, stmt-*, op-*, const-*, lint-*, overview и т.н.)
  anchors=$(grep -oE 'href="#[A-Za-z0-9_.-]+"' "$idx" | sed 's/href="#//; s/"//' | sort -u)
  bad=0
  for a in $anchors; do
    if ! grep -qF "id=\"$a\"" docs/sections/*.html 2>/dev/null; then
      echo "  ЧУПЕН ЛИНК: #$a"
      bad=$((bad + 1))
    fi
  done
  n=$(printf '%s\n' "$anchors" | grep -c . || true)
  echo "  котви: $n, чушки: $bad"
  [ $bad -eq 0 ] || fail=1
fi

if [ $check_only -eq 1 ]; then
  echo
  [ $fail -eq 0 ] && echo "OK: CHECK PASSED" || echo "FAIL"
  exit $fail
fi

# ---------------------------------------------------------------------------
# 3) Сглобяване
# ---------------------------------------------------------------------------
echo
echo "== 3) сглобяване =="
{
  cat <<'HEAD'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>vba-emulator — reference</title>
<meta name="description" content="Complete reference for vba-emulator: a VBA interpreter in Rust for testing VBA code without Excel.">
<link rel="stylesheet" href="styles.css">
</head>
<body id="top">
HEAD

  # ---- странична навигация, сглобена от meta редовете ----
  echo '<nav class="nav">'
  echo '  <p class="nav__brand">vba-emulator</p>'
  echo '  <p class="nav__tagline">VBA interpreter in Rust</p>'
  echo '  <a class="nav__tutorial" href="tutorial.html">New here? Start the tutorial &rarr;</a>'
  echo '  <input class="nav__search" id="search" type="search" placeholder="Filter (e.g. mid)" autocomplete="off">'

  cur_group=""
  # ВАЖНО (поправено 2026-12-22): преди тук за ВСЕКИ ред от toc.txt се
  # създаваха 6 подпроцеса (`head -3 | grep -m1`, 3× `sed -E`, 1× `printf`).
  # 15 секции → ~90 процеса в един subshell → MSYS/Cygwin пада с
  #   "child_copy: cygheap read copy failed ... Win32 error 299"
  #   "couldn't create signal pipe, Win32 error 5"
  # Build-ът умираше МЪЛЧАЛИВО преди да запише index.html (стар файл оставаше).
  # Сега: четем meta реда с bash първите 3 реда и парсваме полетата с
  # ${var#pattern} / ${var%%pattern} — НУЛА подпроцеса в цикъла.
  while IFS='|' read -r kind id file; do
    case "$kind" in ''|\#*) continue;; esac
    file=${file%$'\r'}
    f="docs/sections/$file"
    [ -f "$f" ] || continue
    # взимаме първите 3 реда и търсим този с 'meta:'  (без подпроцес)
    meta=""
    ln_i=0
    while IFS= read -r ln; do
      ln_i=$((ln_i + 1))
      case "$ln" in *'meta:'*) meta=$ln; break;; esac
      [ "$ln_i" -ge 3 ] && break
    done < "$f"
    [ -n "$meta" ] || continue

    # group=X | name=Y | anchor=Z -->
    g=${meta#*group=}; g=${g%%|*}
    nm=${meta#*name=}; nm=${nm%%|*}
    # отрязваме и CR (файловете може да са CRLF), и интервали в края
    g=${g%$'\r'}; nm=${nm%$'\r'}
    g=${g%"${g##*[![:space:]]}"}
    nm=${nm%"${nm##*[![:space:]]}"}
    # anchor е ПОСЛЕДНОТО поле, следвано от ` -->`.
    # Старият `[^|]*` беше greedy и изяждаше ` -->`, затова котвата ставаше
    # `overview -->` и всички link-ове в менюто бяха счупени. Сега режем на
    # първия интервал (валиден id няма интервали).
    an=${meta#*anchor=}; an=${an%%[[:space:]]*}
    an=${an%$'\r'}

    [ -n "$an" ] || continue
    # Защита: котвата трябва да е валиден HTML id (без интервали и `>`).
    case "$an" in
      *[!A-Za-z0-9_-]*) echo "  ГРЕШНА КОТВА в $f: [$an]" >&2; fail=1; continue ;;
    esac
    if [ "$g" != "$cur_group" ]; then
      [ -n "$cur_group" ] && echo '  </details>'
      echo "  <details class=\"nav__group\" open><summary>$g</summary>"
      cur_group="$g"
    fi
    echo "  <a href=\"#$an\">$nm</a>"
  done < "$toc"

  [ -n "$cur_group" ] && echo '  </details>'
  echo '</nav>'

  echo '<main class="main">'
  # ВАЖНО (поправено 2026-12-22): преди тук беше цикъл `while read; do cat
  # "$file"; done < "$toc"`. На Git Bash (MSYS/Cygwin) това създава ~15
  # последователни `cat` процеса и intermittently пада с
  #   "child_copy: cygheap read copy failed ... Win32 error 299"
  #   "couldn't create signal pipe, Win32 error 5"
  # → build-ът умираше по средата и index.html оставаше СТАР (точно затова
  # бъгът с `-->` в href-овете не се поправи при rebuild).
  # Решение: събираме списъка и викаме `cat` ВЕДНЪЖ.
  files=""
  while IFS='|' read -r kind id file; do
    case "$kind" in ''|\#*) continue;; esac
    file=$(printf '%s' "$file" | tr -d '\r')
    [ -f "docs/sections/$file" ] && files="$files docs/sections/$file"
  done < "$toc"
  # shellcheck disable=SC2086
  cat $files
  echo
  echo '</main>'
  echo '<a class="to-top" href="#top">&uarr; top</a>'
  cat <<'FOOT'
<script>
// Search filters the sidebar and the index grid; scroll-spy highlights the
// section in view. No dependencies — works from file:// with no network.
(function () {
  var box = document.getElementById('search');
  if (box) {
    box.addEventListener('input', function () {
      var q = box.value.trim().toLowerCase();
      document.querySelectorAll('.nav a, .grid a').forEach(function (a) {
        var hit = a.textContent.toLowerCase().indexOf(q) !== -1;
        a.classList.toggle('is-hidden', q !== '' && !hit);
      });
    });
  }
  var links = Array.prototype.slice.call(document.querySelectorAll('.nav a[href^="#"]'));
  var byId = {};
  links.forEach(function (a) { byId[a.getAttribute('href').slice(1)] = a; });
  var targets = Object.keys(byId)
    .map(function (id) { return document.getElementById(id); })
    .filter(Boolean);
  if ('IntersectionObserver' in window) {
    var obs = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (!e.isIntersecting) return;
        links.forEach(function (a) { a.classList.remove('is-active'); });
        var a = byId[e.target.id];
        if (a) {
          a.classList.add('is-active');
          var g = a.closest('details');
          if (g) g.open = true;
        }
      });
    }, { rootMargin: '0px 0px -75% 0px' });
    targets.forEach(function (t) { obs.observe(t); });
  }
})();
</script>
</body>
</html>
FOOT
} > "$tmp"

mv "$tmp" "$out"
echo "  → $out"
echo "  размер: $(wc -c < "$out") байта, $(wc -l < "$out") реда"
echo "  id= котви: $(grep -o 'id="' "$out" | wc -l)"
