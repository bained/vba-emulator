//! File-system access modes: sandboxed (default) vs `--sandbox off`.
//!
//! These tests describe the **user-visible** contract, through VBA code and
//! through the real binary, not just through `FileTable`. The CLI tests are
//! here because `--sandbox` lives in the argument parsing, and a flag that is
//! parsed but ignored is worse than no flag.
//!
//! Safety of the tests themselves: every path they touch is created under
//! `%TEMP%` with the process id in the name and removed afterwards.

use std::fs;
use std::path::{Path, PathBuf};

use vba_emulator::Interp;

/// A fresh, empty directory for one test.
fn dir(name: &str) -> PathBuf {
    let p = std::env::temp_dir().join(format!("vba_mode_{}_{}", name, std::process::id()));
    let _ = fs::remove_dir_all(&p);
    let _ = fs::create_dir_all(&p);
    p
}

// ---------------------------------------------------------------------------
// Sandboxed mode (default)
// ---------------------------------------------------------------------------

/// Default `Interp` cannot write outside the sandbox: `Err 52`.
#[test]
fn default_mode_rejects_absolute_path_outside() {
    let mut interp = Interp::new();
    let outside = std::env::temp_dir().join("vba_mode_should_not_exist.txt");
    let _ = fs::remove_file(&outside);
    let code = format!(
        r#"
Sub Main()
    Dim f As Long
    f = FreeFile
    Open "{path}" For Output As #f
    Print #f, "should not happen"
    Close #f
End Sub
"#,
        path = outside.to_string_lossy().replace('\\', "\\\\")
    );
    interp.load(&code).unwrap();
    let err = interp.call("Main", &[]).expect_err("must be rejected");
    let msg = format!("{}", err);
    assert!(msg.contains("Err#52"), "expected Err 52, got: {}", msg);
    assert!(!outside.exists(), "the file must NOT be created");
}

/// A chosen sandbox via `Interp::with_sandbox` works and stays inside.
#[test]
fn with_sandbox_writes_into_the_chosen_directory() {
    let base = dir("chosen");
    let mut interp = Interp::with_sandbox(&base);
    interp
        .load(
            r#"
Sub Main()
    Dim f As Long
    f = FreeFile
    Open "report.txt" For Output As #f
    Print #f, "inside"
    Close #f
End Sub
"#,
        )
        .unwrap();
    interp.call("Main", &[]).unwrap();
    let body = fs::read_to_string(base.join("report.txt")).unwrap();
    assert_eq!(body.trim_end(), "inside");
}

// ---------------------------------------------------------------------------
// Unrestricted mode (--sandbox off)
// ---------------------------------------------------------------------------

/// VBA code can read a file that lives outside the launch directory.
#[test]
fn unrestricted_reads_a_file_from_any_absolute_path() {
    let base = dir("read_abs");
    let data = base.join("input.csv");
    fs::write(&data, "a,b\n1,2\n").unwrap();

    let mut interp = Interp::unrestricted(&base);
    let code = format!(
        r#"
Function FirstLine() As String
    Dim f As Long
    f = FreeFile
    Open "{p}" For Input As #f
    Line Input #f, FirstLine
    Close #f
End Function
"#,
        p = data.to_string_lossy().replace('\\', "\\\\")
    );
    interp.load(&code).unwrap();
    let got = interp.call("FirstLine", &[]).unwrap();
    assert_eq!(got.as_string(), "a,b");
}

/// `CurDir` reports the directory the interpreter was started in, and
/// `ChDir` moves it — the two things a standalone app needs.
#[test]
fn unrestricted_curdir_and_chdir_behave_like_excel() {
    let base = dir("curdir");
    let sub = base.join("sub");
    fs::create_dir_all(&sub).unwrap();

    let mut interp = Interp::unrestricted(&base);
    interp
        .load(
            r#"
Sub Main()
    Debug.Print CurDir()
End Sub
"#,
        )
        .unwrap();
    interp.call("Main", &[]).unwrap();
    let start = interp.output.borrow().lines.last().cloned().unwrap();
    assert_eq!(
        fs::canonicalize(Path::new(&start)).unwrap(),
        fs::canonicalize(&base).unwrap(),
        "CurDir must be the launch directory"
    );

    let mut interp = Interp::unrestricted(&base);
    let code = format!(
        r#"
Sub Main()
    ChDir "{sub}"
    Debug.Print CurDir()
End Sub
"#,
        sub = sub.to_string_lossy().replace('\\', "\\\\")
    );
    interp.load(&code).unwrap();
    interp.call("Main", &[]).unwrap();
    let after = interp.output.borrow().lines.last().cloned().unwrap();
    assert_eq!(
        fs::canonicalize(Path::new(&after)).unwrap(),
        fs::canonicalize(&sub).unwrap(),
        "CurDir must follow ChDir"
    );
}

/// In sandboxed mode `ChDir` is a no-op and `CurDir` stays put — the guard
/// that stops `ChDir "C:\Windows"` from walking out of the sandbox.
#[test]
fn sandboxed_chdir_is_a_no_op() {
    let base = dir("chdir_confined");
    let mut interp = Interp::with_sandbox(&base);
    interp
        .load(
            r#"
Sub Main()
    ChDir "C:\Windows"
    Debug.Print CurDir()
End Sub
"#,
        )
        .unwrap();
    interp.call("Main", &[]).unwrap();
    let got = interp.output.borrow().lines.last().cloned().unwrap();
    assert_eq!(
        fs::canonicalize(Path::new(&got)).unwrap(),
        fs::canonicalize(&base).unwrap(),
        "sandboxed CurDir must not move"
    );
}
