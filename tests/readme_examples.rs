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

/// README, section "As a library" — the three file-access constructors.
///
/// The constructors are the documented API for choosing how much of the file
/// system a program may touch. If one is renamed or removed, this test fails
/// before a reader hits a compile error.
#[test]
fn readme_sandbox_constructors() {
    let scratch = std::env::temp_dir().join(format!("vba_readme_sandbox_{}", std::process::id()));
    let _ = std::fs::create_dir_all(&scratch);

    // Sandboxed: confined to the default sandbox.
    let a = Interp::new();
    assert!(a.files.is_restricted(), "Interp::new must be sandboxed");

    // Confined to a chosen directory.
    let b = Interp::with_sandbox(&scratch);
    assert!(b.files.is_restricted(), "with_sandbox stays confined");
    assert_eq!(
        std::fs::canonicalize(b.files.sandbox()).unwrap(),
        std::fs::canonicalize(&scratch).unwrap()
    );

    // Full access, starting in that directory.
    let c = Interp::unrestricted(&scratch);
    assert!(
        !c.files.is_restricted(),
        "unrestricted must not be confined"
    );
    assert_eq!(
        std::fs::canonicalize(c.files.cur_dir()).unwrap(),
        std::fs::canonicalize(&scratch).unwrap()
    );
}

/// `docs/sections/sandbox-modes.html`, "From Rust" — the exact snippet shown
/// on that page. `doc-verify.sh` cannot compile Rust, so this test is the only
/// thing that keeps the page from drifting away from the real API.
#[test]
fn docs_sandbox_modes_from_rust_snippet() {
    use vba_emulator::Interp;

    // The three lines, verbatim from the page (the `mut` there is for callers
    // that go on to run something; this test only inspects them).
    let a = Interp::new(); // %TEMP%\vba_sandbox
    let b = Interp::with_sandbox("./data"); // a chosen directory
    let c = Interp::unrestricted("./data"); // full access, start in ./data

    // And what the page claims they mean.
    assert!(a.files.is_restricted(), "Interp::new is sandboxed");
    assert!(b.files.is_restricted(), "with_sandbox is sandboxed");
    assert!(!c.files.is_restricted(), "unrestricted is not sandboxed");

    // None of them silently enables Shell.
    assert!(!a.shell_allowed() && !b.shell_allowed() && !c.shell_allowed());
}

/// README, section "Running programs" — `--allow-shell` is separate from
/// `--sandbox`, so a reader can grant one without the other.
#[test]
fn readme_allow_shell_is_independent_of_sandbox() {
    let scratch = std::env::temp_dir().join(format!("vba_readme_shell_{}", std::process::id()));
    let _ = std::fs::create_dir_all(&scratch);

    // File access open, processes still denied.
    let a = Interp::unrestricted(&scratch);
    assert!(!a.shell_allowed(), "unrestricted must not enable Shell");

    // Processes allowed, file access still confined.
    let b = Interp::new().allow_shell();
    assert!(b.shell_allowed());
    assert!(
        b.files.is_restricted(),
        "allow_shell must not open the files"
    );

    // Both, as the README sample shows.
    let c = Interp::unrestricted(&scratch).allow_shell();
    assert!(c.shell_allowed());
    assert!(!c.files.is_restricted());
}
