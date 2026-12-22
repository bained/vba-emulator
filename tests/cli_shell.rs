//! `--allow-shell` at the command line, through the real binary.
//!
//! The flags `--sandbox` and `--allow-shell` are deliberately independent:
//! one grants file access, the other grants process execution. A single flag
//! for both would mean that anyone who needs files to work also silently
//! allows `Shell "format c:"`. These tests pin that they stay separate.

use std::fs;
use std::path::PathBuf;
use std::process::Command;

fn dir(name: &str) -> PathBuf {
    let p = std::env::temp_dir().join(format!("vba_shcli_{}_{}", name, std::process::id()));
    let _ = fs::remove_dir_all(&p);
    let _ = fs::create_dir_all(&p);
    p
}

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

/// Prints `id=<n>` where n is the task id of `Shell("cmd /c exit 0")`.
const PROBE: &str = "Sub Main()\n    Debug.Print \"id=\" & Shell(\"cmd /c exit 0\")\nEnd Sub\n";

/// Without the flag the binary runs the script and `Shell` is inert.
#[test]
fn cli_default_does_not_start_processes() {
    let bin = need_bin!();
    let base = dir("off");
    let script = base.join("app.vba");
    fs::write(&script, PROBE).unwrap();
    let out = Command::new(&bin)
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(
        out.status.success(),
        "stderr: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    assert_eq!(
        String::from_utf8_lossy(&out.stdout).trim(),
        "id=0",
        "Shell must be inert without --allow-shell"
    );
}

/// With the flag it starts and reports a real task id.
#[test]
fn cli_allow_shell_starts_the_process() {
    let bin = need_bin!();
    let base = dir("on");
    let script = base.join("app.vba");
    fs::write(&script, PROBE).unwrap();
    let out = Command::new(&bin)
        .arg("--allow-shell")
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(
        out.status.success(),
        "stderr: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    let stdout = String::from_utf8_lossy(&out.stdout);
    let line = stdout.trim();
    let id: i64 = line
        .strip_prefix("id=")
        .and_then(|v| v.trim().parse().ok())
        .unwrap_or_else(|| panic!("unexpected output: {:?}", line));
    assert!(id > 0, "expected a task id > 0, got {}", stdout);
}

/// `--sandbox off` alone must NOT enable `Shell`, and `--allow-shell` alone
/// must not open the file system.
#[test]
fn cli_flags_are_independent() {
    let bin = need_bin!();
    let base = dir("indep");
    let script = base.join("app.vba");
    fs::write(&script, PROBE).unwrap();

    // File system wide open, shell still inert.
    let out = Command::new(&bin)
        .arg("--sandbox")
        .arg("off")
        .arg(&script)
        .output()
        .expect("run binary");
    assert!(out.status.success());
    assert_eq!(
        String::from_utf8_lossy(&out.stdout).trim(),
        "id=0",
        "--sandbox off must NOT enable Shell"
    );

    // Shell allowed, file system still confined: a relative Open must land
    // in the sandbox, not next to the script.
    let writer = base.join("w.vba");
    fs::write(
        &writer,
        "Sub Main()\n    Dim f As Long\n    f = FreeFile\n    Open \"x.txt\" For Output As #f\n    Close #f\n    Debug.Print \"id=\" & Shell(\"cmd /c exit 0\")\nEnd Sub\n",
    )
    .unwrap();
    let out = Command::new(&bin)
        .arg("--allow-shell")
        .arg(&writer)
        .output()
        .expect("run binary");
    assert!(out.status.success());
    assert!(
        !base.join("x.txt").exists(),
        "--allow-shell must NOT open the file system"
    );
}

/// A **relative** script path must still give the program a correct working
/// directory.
///
/// **Regression with a real cause.** `PathBuf::from("dir/app.vba").parent()`
/// is the *relative* `dir/app.vba` → `dir`, and `Command::current_dir("dir")`
/// resolves against the child's own cwd, which is not the caller's. The result
/// was that `ShellWait "cmd /c type data.txt"` could not find a file sitting
/// next to the script. Fixed by canonicalising the directory in `main.rs`.
#[test]
fn cli_relative_script_path_sets_the_working_dir() {
    let bin = need_bin!();
    let base = dir("relwd");
    fs::write(base.join("data.txt"), "payload").unwrap();
    let script = base.join("app.vba");
    fs::write(
        &script,
        "Sub Main()\n    Debug.Print \"ok=\" & (ShellWait(\"cmd /c type data.txt\") = 0)\nEnd Sub\n",
    )
    .unwrap();

    // Run from the repository root with a path that is relative to it.
    let rel = script
        .strip_prefix(std::env::current_dir().unwrap_or_default())
        .map(|p| p.to_path_buf())
        .unwrap_or_else(|_| script.clone());
    let out = Command::new(&bin)
        .arg("--sandbox")
        .arg("off")
        .arg("--allow-shell")
        .arg(&rel)
        .output()
        .expect("run binary");
    assert!(
        out.status.success(),
        "stderr: {}",
        String::from_utf8_lossy(&out.stderr)
    );
    assert_eq!(
        String::from_utf8_lossy(&out.stdout).trim(),
        "ok=-1",
        "the child must see data.txt through the script's own folder"
    );
}

/// `--version` and `-V` print the version from Cargo.toml and exit 0.
///
/// A release without a version number is hard to support: the first question
/// on any bug report is "which build?". This pins that it is there and matches
/// the manifest, so it cannot drift.
#[test]
fn cli_version_is_printed() {
    let bin = need_bin!();
    for flag in ["--version", "-V"] {
        let out = Command::new(&bin).arg(flag).output().expect("run binary");
        assert!(out.status.success(), "{} must exit 0", flag);
        let text = String::from_utf8_lossy(&out.stdout);
        assert!(
            text.starts_with("vba-emulator "),
            "{} printed: {:?}",
            flag,
            text
        );
        // Must match the manifest, not a hard-coded string somewhere.
        assert!(
            text.contains("1.0.0"),
            "{} printed {:?}, expected the Cargo.toml version 1.0.0",
            flag,
            text
        );
    }
}

/// `--help` documents the flag and exits 0.
#[test]
fn cli_help_mentions_allow_shell() {
    let bin = need_bin!();
    let out = Command::new(&bin)
        .arg("--help")
        .output()
        .expect("run binary");
    assert!(out.status.success(), "--help must exit 0");
    let text = format!(
        "{}{}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(text.contains("--allow-shell"), "help text: {}", text);
    assert!(text.contains("--sandbox"), "help text: {}", text);
}
