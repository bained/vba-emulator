#!/usr/bin/env bash
# scripts/doc-verify.sh — изпълнява ВСЕКИ пример от docs/sections/ и сравнява
# изхода с блока <pre class="out">. Ключовото изискване: документацията не може
# да показва код, който не работи.
#
# Използва САМО perl (python3 на Windows е Store alias и не е надежден).
#
# Употреба: doc-verify.sh [<section.html>]
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
set -uo pipefail
cd /f/Desktop/tmp/programming/vba/VBA_emulator

bin=target/debug/vba-emulator.exe
[ -x "$bin" ] || { echo "няма $bin — build първо"; exit 1; }

work=scripts/_docverify
rm -rf "$work"; mkdir -p "$work"

out=scripts/_out.docverify.txt
: > "$out"

files=""
if [ $# -gt 0 ]; then
  files="$1"
else
  files=$(ls docs/sections/*.html 2>/dev/null | grep -v '00-index')
fi

pass=0; failed=0

# Извлича двойките (код, очакван изход) от един HTML файл чрез perl.
extract() {
  perl -0777 -e '
    use strict; use warnings;
    my ($src, $work, $base) = @ARGV;
    local $/; open(my $fh, "<:encoding(UTF-8)", $src) or die $!;
    my $html = <$fh>; close $fh;
    my @codes = ($html =~ m{<pre><code>(.*?)</code></pre>}gs);
    my @outs  = ($html =~ m{<pre class="out">(.*?)</pre>}gs);
    my $n = @codes < @outs ? scalar(@codes) : scalar(@outs);
    for my $i (0 .. $n - 1) {
      my ($c, $o) = ($codes[$i], $outs[$i]);
      for ($c, $o) {
        s/&lt;/</g; s/&gt;/>/g; s/&quot;/"/g; s/&apos;/'"'"'/g; s/&amp;/&/g;
        s/^\s*\n//; s/\n\s*$//;
      }
      open(my $cf, ">:encoding(UTF-8)", "$work/$base.$i.vba")      or die $!; print $cf "$c\n"; close $cf;
      open(my $of, ">:encoding(UTF-8)", "$work/$base.$i.expected") or die $!; print $of "$o";   close $of;
      print "$base.$i\n";
    }
  ' "$1" "$work" "$(basename "$1" .html)"
}

for f in $files; do
  [ -f "$f" ] || continue
  extract "$f" > "$work/list.txt" 2>/dev/null || true
  [ -s "$work/list.txt" ] || continue

  # ── Проверка: всеки <pre><code> трябва да има <pre class="out"> ───────
  # Старият код вземаше min(Ncodes, Nouts): ако по средата на файла един
  # пример загубеше своя изход, ВСИЧКИ следващи се разместваха и сравняваха
  # сгрешен очакван текст — при тихо PASS. Тук това е грешка.
  # Изключени са файловете без примери (00-index) и нарочно непроверяваните
  # CLI блокове (маркирани с `<!-- no-verify -->` пред <pre>).
  if [ "$f" != "docs/sections/00-index.html" ]; then
    ncode=$(perl -0777 -ne '
      my $h = $_;
      # махаме блоковете, маркирани като непроверявани
      $h =~ s{<!--\s*no-verify[^>]*-->.*?</pre>}{}gs;
      my @c = ($h =~ m{<pre><code>.*?</code></pre>}gs);
      print scalar(@c);
    ' "$f")
    nout=$(perl -0777 -ne '
      my @o = ($_ =~ m{<pre class="out">.*?</pre>}gs);
      print scalar(@o);
    ' "$f")
    if [ "$ncode" != "$nout" ]; then
      echo "FAIL  $f — $ncode code block(s) but $nout out block(s)" >> "$out"
      echo "      (each <pre><code> needs a following <pre class=\"out\">;" >> "$out"
      echo "       mark intentionally unchecked blocks with <!-- no-verify -->)" >> "$out"
      failed=$((failed + 1))
      continue
    fi
  fi

  # Секциите за `Shell` документират какво прави флагът `--allow-shell`.
  # Без флага примерите правилно връщат 0 и очакваният изход не се показва —
  # значи примерът не би могъл да докаже нищо. Затова САМО за тази секция
  # подаваме флага. Всички команди в нея са безопасни (`cmd /c exit N`),
  # защото тест, който трие, е тест, който може да изтрие нещо чуждо.
  extra=""
  case "$f" in
    *shell.html) extra="--allow-shell" ;;
  esac

  while read -r name; do
    [ -f "$work/$name.vba" ] || continue
    # shellcheck disable=SC2086
    "$bin" $extra "$work/$name.vba" Demo > "$work/$name.actual" 2>&1
    rc=$?
    if [ $rc -ne 0 ]; then
      echo "FAIL  $f [$name] — exit $rc" >> "$out"
      head -2 "$work/$name.actual" | sed 's/^/       /' >> "$out"
      failed=$((failed + 1))
      continue
    fi
    if diff -q "$work/$name.expected" "$work/$name.actual" > /dev/null 2>&1; then
      pass=$((pass + 1))
    else
      # Нормализираме: CRLF→LF (изходът на Windows е CRLF) и без значение на
      # финалния newline (генерирането от HTML губи/добавя един).
      if [ "$(tr -d '\r' < "$work/$name.expected" | sed -e '$a\' )" \
           = "$(tr -d '\r' < "$work/$name.actual" | sed -e '$a\' )" ]; then
        pass=$((pass + 1))
      else
        echo "FAIL  $f [$name] — output differs" >> "$out"
        diff -u <(tr -d '\r' < "$work/$name.expected") \
                <(tr -d '\r' < "$work/$name.actual") 2>/dev/null \
          | head -14 | sed 's/^/       /' >> "$out"
        failed=$((failed + 1))
      fi
    fi
  done < "$work/list.txt"
done

{
  echo "=== doc-verify ==="
  echo "  PASS: $pass"
  echo "  FAIL: $failed"
} >> "$out"
cat "$out"
rm -rf "$work"
[ $failed -eq 0 ] && exit 0 || exit 1
