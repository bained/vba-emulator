//! The `--sandbox` CLI flag, tested through the real binary.
//!
//! Why here and not only in unit tests: a flag that is parsed but ignored is
//! worse than no flag at all. These tests run the compiled executable with
//! each form of the flag and check what actually lands on disk.
//!
//! Every path is created under `%TEMP%` and removed afterwards.

use std::fs;
use std::path::PathBuf;
use std::process::Command;

/// A fresh, empty directory for one test.
fn dir(name: &str) -> PathBuf {
    let p = std::env::temp_dir().join(format!("vba_cli_{}_{}", name, std::process::id()));
    let _ = fs::remove_dir_all(&p);
    let _ = fs::create_dir_all(&p);
    p
}

/// Path to the compiled CLI binary next to the test binaries.
fn binary() -> Option<PathBuf> {
    let exe = std::env::current_exe().ok()?;
    let mut p = exe.parent()?.parent()?.to_path_buf();
    p.push(if cfg!(windows) {
        "vba-emulator.exe"
    } else {
        "vba-emulator"
    });
    p.exists().then_some(p)
}

/// Skips the test when the binary is missing (e.g. `cargo test --lib`).
macro_rules! need_bin {
    () => {
        match binary() {
            Some(b) => b,
            None => {
                eprintln!("skipping: build the CLI first (cargo build --all-targets)");
                return;
            }
        }
    };
}

/// `--sandbox off` on the command line actually reaches the interpreter:
/// a relative `Open` lands next to the `.vba` file.
#[test]
fn cli_sandbox_off_writes_next_to_the_script() {
    let bin = need_bin!();
    let base = dir("off");
    let script = base.join("app.vba");
    fs::write(
        &script,
        r#"
Sub Main()
    Dim f As Long
    f = FreeFile
    Open "out.txt" For Output As #f
    Print #f, "from-cli"
    Close #f
End Sub
"#,
    )
    .unwrap();

    let out = Command::new(&bin)
        .arg("--sandbox")
        .arg("off")
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(
        out.status.success(),
        "binary failed: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    let written = base.join("out.txt");
    assert!(
        written.exists(),
        "relative Open must land next to the .vba file with --sandbox off"
    );
    assert_eq!(fs::read_to_string(&written).unwrap().trim_end(), "from-cli");
}

/// Without the flag the same script writes into the sandbox instead.
#[test]
fn cli_default_is_still_sandboxed() {
    let bin = need_bin!();
    let base = dir("on");
    let script = base.join("app.vba");
    fs::write(
        &script,
        r#"
Sub Main()
    Dim f As Long
    f = FreeFile
    Open "out.txt" For Output As #f
    Print #f, "from-cli"
    Close #f
End Sub
"#,
    )
    .unwrap();

    let out = Command::new(&bin)
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(out.status.success(), "binary failed");
    assert!(
        !base.join("out.txt").exists(),
        "without --sandbox off the script must NOT write next to itself"
    );
}

/// `--sandbox <dir>` confines writes to the given directory.
#[test]
fn cli_sandbox_directory_is_respected() {
    let bin = need_bin!();
    let base = dir("dironly");
    let target = base.join("chosen");
    fs::create_dir_all(&target).unwrap();
    let script = base.join("app.vba");
    fs::write(
        &script,
        r#"
Sub Main()
    Dim f As Long
    f = FreeFile
    Open "out.txt" For Output As #f
    Print #f, "chosen"
    Close #f
End Sub
"#,
    )
    .unwrap();

    let out = Command::new(&bin)
        .arg("--sandbox")
        .arg(&target)
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(out.status.success(), "binary failed");
    assert!(target.join("out.txt").exists(), "must write into <dir>");
    assert!(
        !base.join("out.txt").exists(),
        "must not write next to the script"
    );
}

/// `--sandbox=off` (one token) is equivalent to `--sandbox off`.
#[test]
fn cli_sandbox_equals_form_is_accepted() {
    let bin = need_bin!();
    let base = dir("eq");
    let script = base.join("app.vba");
    fs::write(&script, "Sub Main()\n    Debug.Print \"ok\"\nEnd Sub\n").unwrap();
    let out = Command::new(&bin)
        .arg("--sandbox=off")
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(
        out.status.success(),
        "--sandbox=off rejected: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    assert_eq!(String::from_utf8_lossy(&out.stdout).trim(), "ok");
}

/// An unknown option is an error, not a silently ignored token.
#[test]
fn cli_unknown_option_is_rejected() {
    let bin = need_bin!();
    let out = Command::new(&bin)
        .arg("--nonsense")
        .arg("x.vba")
        .output()
        .expect("run binary");
    assert_eq!(out.status.code(), Some(2), "expected usage exit code 2");
    let err = String::from_utf8_lossy(&out.stderr);
    assert!(err.contains("unknown option"), "got: {}", err);
}

/// `--sandbox` without a value must say so, not swallow the file name.
#[test]
fn cli_sandbox_without_value_is_rejected() {
    let bin = need_bin!();
    let out = Command::new(&bin)
        .arg("--sandbox")
        .output()
        .expect("run binary");
    assert_eq!(out.status.code(), Some(2));
    let err = String::from_utf8_lossy(&out.stderr);
    assert!(err.contains("needs a value"), "got: {}", err);
}

/// `--lint` still works now that the argument parser was rewritten.
#[test]
fn cli_lint_still_works() {
    let bin = need_bin!();
    let base = dir("lint");
    let script = base.join("ok.vba");
    fs::write(
        &script,
        "Option Explicit\n\nSub Main()\n    Dim x As Long\n    x = 1\nEnd Sub\n",
    )
    .unwrap();
    let out = Command::new(&bin)
        .arg("--lint")
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(
        out.status.success(),
        "--lint failed: {}",
        String::from_utf8_lossy(&out.stdout)
    );
}
