//! `Shell` and `ShellWait`, tested through VBA source and the real binary.
//!
//! **Safety:** every command started here is read-only or does nothing:
//!   `exit N`  — terminate cmd immediately
//!   `dir`     — list files
//! Never `del`, `rd`, `format`, `copy` — a test that deletes is a test that can
//! delete something of the developer's.
//!
//! The contract under test (see `src/shell.rs` for the Excel measurements):
//! * disabled by default — `Shell` returns 0 and starts nothing;
//! * with `--allow-shell` it returns a positive task id (we use the PID);
//! * `ShellWait` waits and turns a non-zero exit code into `Err 5`.

use std::fs;
use std::path::PathBuf;

use vba_emulator::Interp;

fn dir(name: &str) -> PathBuf {
    let p = std::env::temp_dir().join(format!("vba_shell_{}_{}", name, std::process::id()));
    let _ = fs::remove_dir_all(&p);
    let _ = fs::create_dir_all(&p);
    p
}

// ---------------------------------------------------------------------------
// The safe default
// ---------------------------------------------------------------------------

/// **The most important test in this file.** Without `--allow-shell` a program
/// that calls `Shell` must not start anything, and must not crash — it gets 0
/// so that `If Shell(x) = 0 Then ...` still works.
#[test]
fn shell_is_disabled_by_default() {
    let mut interp = Interp::new();
    interp
        .load(
            r#"
Function TryRun() As Long
    TryRun = Shell("cmd /c exit 0")
End Function
"#,
        )
        .unwrap();
    let got = interp.call("TryRun", &[]).unwrap();
    assert_eq!(
        got.as_int(),
        Some(0),
        "Shell must return 0 when not allowed"
    );
}

/// The default is not accidentally flipped by a constructor.
#[test]
fn no_constructor_enables_shell_implicitly() {
    assert!(!Interp::new().shell_allowed(), "Interp::new");
    assert!(
        !Interp::with_sandbox(dir("c1")).shell_allowed(),
        "with_sandbox"
    );
    assert!(
        !Interp::unrestricted(dir("c2")).shell_allowed(),
        "unrestricted — file access must NOT imply process access"
    );
}

// ---------------------------------------------------------------------------
// When allowed
// ---------------------------------------------------------------------------

/// With `allow_shell()` a real process starts and a positive id comes back.
#[test]
fn allow_shell_returns_a_positive_task_id() {
    let mut interp = Interp::new().allow_shell();
    assert!(interp.shell_allowed());
    interp
        .load(
            r#"
Function Run() As Long
    Run = Shell("cmd /c exit 0")
End Function
"#,
        )
        .unwrap();
    let got = interp.call("Run", &[]).unwrap();
    let id = got.as_int().expect("Shell must return a number");
    assert!(id > 0, "expected a task id > 0, got {}", id);
}

/// `ShellWait` returns 0 for a successful command.
#[test]
fn shell_wait_returns_zero_on_success() {
    let mut interp = Interp::new().allow_shell();
    interp
        .load(
            r#"
Function Run() As Long
    Run = ShellWait("cmd /c exit 0")
End Function
"#,
        )
        .unwrap();
    let got = interp.call("Run", &[]).unwrap();
    assert_eq!(got.as_int(), Some(0));
}

/// A failing command surfaces its **exit code as the value**, with no error.
///
/// Bug 50 (`_FIXED.md`): `ShellWait` used to raise `Err 5` for any non-zero
/// exit, which made `findstr`, `diff` and `exit 1` — all *normal* outcomes —
/// indistinguishable from a failed start. The exit code is now the result.
///
/// Measured: `ShellWait("cmd /c exit 7")` → `7`, `Err.Number` → `0`.
#[test]
fn shell_wait_returns_the_exit_code_without_an_error() {
    let mut interp = Interp::new().allow_shell();
    interp
        .load(
            r#"
Function Run() As Long
    On Error Resume Next
    Dim c As Long
    c = ShellWait("cmd /c exit 7")
    If Err.Number <> 0 Then
        Run = 900 + Err.Number
    Else
        Run = c
    End If
End Function
"#,
        )
        .unwrap();
    let got = interp.call("Run", &[]).unwrap();
    assert_eq!(
        got.as_int(),
        Some(7),
        "a non-zero exit code is the RESULT, not an error (bug 50)"
    );
}
