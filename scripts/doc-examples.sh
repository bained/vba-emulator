#!/usr/bin/env bash
# scripts/doc-examples.sh — проверява, че примерите в README РАБОТЯТ.
#
# Защо не с ръчен `rustc`: на Windows `--extern` не намира транзитивните
# зависимости (miniz_oxide) без пълния `-L dependency` набор, а cargo при този
# проект слага артефактите в build/*/out/. Затова ползваме ИСТИНСКИ integration
# тест — това е начинът, по който cargo гарантира, че линкването е вярно.
export PATH="/usr/local/bin:/usr/bin:/bin:/mingw64/bin:/c/Windows/system32:/c/Program Files/Git/cmd:$HOME/.cargo/bin"
export LANG=en_US.UTF-8 LC_ALL=en_US.UTF-8
export CARGO_TERM_COLOR=never
set -uo pipefail

cd /f/Desktop/tmp/programming/vba/VBA_emulator

CARGO="$HOME/.cargo/bin/cargo"
[ -x "$CARGO" ] || CARGO="cargo"

test_file=tests/readme_examples.rs

cat > "$test_file" <<'RUST'
//! Примерите от `README.md` — компилират се и минават.
//!
//! **Защо съществува този файл:** README, който показва код, който не се
//! компилира, е по-лош от липсващ README. Ако промениш API-то и забравиш
//! README, този тест ще падне и ще те подсети.
//!
//! Правило: **всяко парче Rust код от README идва тук.**

use vba_emulator::{Interp, VbaValue};

/// README, секция „Why“ — функция, викана от Rust.
#[test]
fn readme_factorial_from_rust() {
    let mut interp = Interp::new();
    interp
        .load(
            r#"
Function Factorial(n As Long) As Long
    If n <= 1 Then Factorial = 1 Else Factorial = n * Factorial(n - 1)
End Function
"#,
        )
        .unwrap();
    let got = interp.call("Factorial", &[VbaValue::Int(6)]).unwrap();
    assert_eq!(got.as_int(), Some(720), "README твърди 720");
}

/// README, секция „From Rust“ — Main + output.
#[test]
fn readme_main_and_output() {
    let mut interp = Interp::new();
    interp
        .load(
            r#"
Sub Main()
    Debug.Print Factorial(6)
End Sub
Function Factorial(n As Long) As Long
    If n <= 1 Then Factorial = 1 Else Factorial = n * Factorial(n - 1)
End Function
"#,
        )
        .unwrap();
    interp.call("Main", &[]).unwrap();
    let lines: Vec<String> = interp.output.borrow().lines.clone();
    assert_eq!(lines, vec!["720".to_string()]);
}

/// README section about `Set d(k) = v` (real code from a production project).
#[test]
fn readme_dictionary_write_by_key() {
    let mut interp = Interp::new();
    interp
        .load(
            r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set d("inner") = CreateObject("Scripting.Dictionary")
    d("inner")("id") = "42"
    Debug.Print d("inner")("id")
End Sub
"#,
        )
        .unwrap();
    interp.call("Main", &[]).unwrap();
    assert_eq!(interp.output.borrow().lines[0], "42");
}
RUST

echo "== cargo test --test readme_examples =="
"$CARGO" test --test readme_examples > scripts/_out.doc.txt 2>&1
rc=$?
grep -E 'test result|^test |error' scripts/_out.doc.txt | head -20
echo "exit=$rc"
exit $rc
