//! Lint L13 (`Argument not optional`) and the L1 extension, through the real
//! binary.
//!
//! Why a separate file and not only unit tests: L13 is a **new exit code 1**
//! for code that used to pass `--lint`. A wrong positive breaks CI for real
//! users, so both directions are locked here:
//!
//! * code that Excel compiles must stay silent and exit `0`;
//! * code Excel refuses must be reported, on the **exact line**.
//!
//! The samples below were run against the binary when this test was written
//! (`cargo run -- --lint scripts/_tmp_bad.bas`), and the expected output is
//! what it printed.

use std::fs;
use std::path::PathBuf;
use std::process::Command;

/// Path to the compiled CLI binary (`target/debug/vba-emulator[.exe]`).
///
/// Тестовите изпълними файлове на това репо се намират в
/// `target/debug/build/<hash>/out/`, а CLI бинарникът — в `target/debug/`, значи
/// се търси **нагоре** по дървото, а не с фиксиран брой нива (точното
/// разстояние зависи от профила и от `build.rs`).
fn binary() -> Option<PathBuf> {
    let name = if cfg!(windows) {
        "vba-emulator.exe"
    } else {
        "vba-emulator"
    };
    let mut dir = std::env::current_exe().ok()?;
    for _ in 0..8 {
        dir = dir.parent()?.to_path_buf();
        let candidate = dir.join(name);
        if candidate.exists() {
            return Some(candidate);
        }
    }
    None
}

/// Skips the test when the binary is missing (e.g. `cargo test --lib`).
macro_rules! need_bin {
    () => {
        match binary() {
            Some(b) => b,
            None => {
                eprintln!("skipping: build the CLI first (cargo build --all-targets)");
                return (String::new(), 0);
            }
        }
    };
}

/// Writes `src` to a temp `.bas` and returns `(stdout, exit_code)` of `--lint`.
fn lint(name: &str, src: &str) -> (String, i32) {
    let bin = need_bin!();
    let dir = std::env::temp_dir().join(format!("vba_l13_{}_{}", name, std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    let _ = fs::create_dir_all(&dir);
    let file = dir.join("sample.bas");
    fs::write(&file, src).expect("write sample");
    let out = Command::new(bin)
        .arg("--lint")
        .arg(&file)
        .output()
        .expect("run the CLI");
    let _ = fs::remove_dir_all(&dir);
    (
        String::from_utf8_lossy(&out.stdout).to_string(),
        out.status.code().unwrap_or(-1),
    )
}

/// Lines of every `L13` report, in order of appearance.
fn l13_lines(stdout: &str) -> Vec<String> {
    stdout
        .lines()
        .filter(|l| l.contains("L13"))
        .filter_map(|l| {
            let start = l.find("(line ")? + "(line ".len();
            let rest = &l[start..];
            let end = rest.find(')')?;
            Some(rest[..end].to_string())
        })
        .collect()
}

/// The kind of code real macros contain: procedure names that collide with
/// dictionary members, implicit `.Item` reads, `Function` index access, named
/// arguments, `ParamArray`, `Optional` without a default, `Property Get`.
/// Excel compiles it, so `--lint` must stay silent (exit 0).
const CLEAN: &str = r#"Option Explicit

Private Enum Colour
    Red
    Blue = 10
End Enum

Public Const FX_PER_UNIT As Double = 1.95583

Private m_rates As Variant
Private m_cacheLabel As String

Public Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    Debug.Print d("a")
    Debug.Print d.Exists("a")
    Debug.Print Item(1)

    Dim arr(2) As Long
    arr(0) = 7
    Debug.Print arr(0)

    Debug.Print Greet("Ada")
    Debug.Print Greet("Ada", "Hi")
    Debug.Print SumAll(1, 2, 3)
    Debug.Print SumAll()
    Debug.Print Total(2, 3)
    Debug.Print Total(2, b:=3)

    If Item(1) > 0 Then
        Debug.Print "positive"
    End If
End Sub

Private Function Item(ByVal i As Long) As Long
    Item = i * 10
End Function

Private Function Greet(ByVal name As String, Optional ByVal greeting As String = "Hello") As String
    Greet = greeting & " " & name
End Function

Private Function SumAll(ParamArray nums() As Variant) As Long
    Dim v As Variant
    For Each v In nums
        SumAll = SumAll + v
    Next v
End Function

Private Function Total(ByVal a As Long, ByVal b As Long) As Long
    Total = a + b
End Function
"#;

#[test]
fn clean_code_has_no_l13_and_exits_zero() {
    let (stdout, code) = lint("clean", CLEAN);
    assert!(
        l13_lines(&stdout).is_empty(),
        "false positive on code Excel compiles:\n{}",
        stdout
    );
    assert_eq!(code, 0, "clean code must exit 0:\n{}", stdout);
}

#[test]
fn statements_and_expression_calls_report_their_exact_lines() {
    // Line map of BAD below (the literal starts on the `Option Explicit` line):
    //   1 Option Explicit · 2 Sub Main() · 3 `Two 1` · 4 `If Two(1)` ·
    //   7 `Total 1, 2` · 8 `Blank 1,` · 20 `Public Const` after `End Sub`
    const BAD: &str = r#"Option Explicit
Sub Main()
    Two 1
    If Two(1) > 0 Then
        Debug.Print "x"
    End If
    Total 1, 2
    Blank 1,
End Sub

Private Sub Two(ByVal a As Long, ByVal b As Long)
End Sub

Private Sub Total(ByVal a As Long, ByVal b As Long, ByVal c As Long)
End Sub

Private Sub Blank(ByVal a As Long, ByVal b As Long)
End Sub

Public Const LATE_CONST As Long = 27
"#;
    let (stdout, code) = lint("bad", BAD);
    assert_eq!(
        l13_lines(&stdout),
        vec!["3", "4", "7", "8"],
        "every call with a missing required parameter, on its line:\n{}",
        stdout
    );
    assert!(
        stdout.contains("L1 (line 20)"),
        "a declaration after `End Sub` is L1:\n{}",
        stdout
    );
    assert_eq!(code, 1, "errors must exit 1:\n{}", stdout);
}

#[test]
fn explicit_empty_is_not_a_missing_argument() {
    // T212 R22, measured 2026-12-24: Excel accepts `Two(Empty, 0)` — `Empty` is
    // a passed value, not a gap. Before the fix this exited 1 with
    // `L13 ... required parameter(s) 'a'`, and T212's `--lint` gate (which runs
    // on every build) failed on working code.
    const SRC: &str = r#"Option Explicit
Private Sub Two(ByVal a As Variant, ByVal b As Long)
    Debug.Print "two"
End Sub
Sub Main()
    Two 0, 0
    Two Nothing, 0
    Two Empty, 0
End Sub
"#;
    let (stdout, code) = lint("r22", SRC);
    assert!(
        l13_lines(&stdout).is_empty(),
        "`Empty` is a passed argument:\n{}",
        stdout
    );
    assert_eq!(code, 0, "no false positive, exit 0:\n{}", stdout);
}

#[test]
fn blank_positions_are_still_missing() {
    // The other side of R22: a real gap (`Two , 0`) and a trailing comma
    // (`Two 1,`) must keep being reported — the fix must not switch the rule off.
    const SRC: &str = r#"Option Explicit
Private Sub Two(ByVal a As Variant, ByVal b As Long)
    Debug.Print "two"
End Sub
Sub Main()
    Two , 0
    Two 1,
End Sub
"#;
    let (stdout, code) = lint("r22gaps", SRC);
    assert_eq!(l13_lines(&stdout), vec!["6", "7"], "{}", stdout);
    assert_eq!(code, 1, "{}", stdout);
}

/// **R23 (T212, 2026-12-24):** L13 must see procedures from **other modules**
/// of the same project. Before this, `Victim(1)` with `Victim` in `modA.bas`
/// exited 0 with no output, while Excel refuses the module.
#[test]
fn r23_cross_module_missing_argument_is_reported() {
    const MOD_A: &str = "Attribute VB_Name = \"modA\"\nOption Explicit\n\
        Public Function Victim(ByVal a As Variant, ByVal b As Long) As Long\n\
            Victim = b\nEnd Function\n";
    const MOD_B_HOLE: &str = "Attribute VB_Name = \"modB2\"\nOption Explicit\n\
        Public Function Caller2() As Long\n\
            Caller2 = Victim(1)\nEnd Function\n";
    const MOD_B_EMPTY: &str = "Attribute VB_Name = \"modB\"\nOption Explicit\n\
        Public Function Caller() As Long\n\
            Caller = Victim(Empty, 0)\nEnd Function\n";

    let dir = std::env::temp_dir().join(format!("vba_r23_{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    let _ = fs::create_dir_all(&dir);
    let a = dir.join("modA.bas");
    let hole = dir.join("modB-hole.bas");
    let empty = dir.join("modB-empty.bas");
    fs::write(&a, MOD_A).unwrap();
    fs::write(&hole, MOD_B_HOLE).unwrap();
    fs::write(&empty, MOD_B_EMPTY).unwrap();

    let Some(bin) = binary() else {
        eprintln!("skipping: build the CLI first (cargo build --all-targets)");
        return;
    };
    let run = |extra: &[&str]| {
        let out = Command::new(&bin)
            .arg("--lint")
            .arg(&a)
            .args(extra)
            .output()
            .expect("run the CLI");
        (
            String::from_utf8_lossy(&out.stdout).to_string(),
            out.status.code().unwrap_or(-1),
        )
    };

    // Дупката → L13, и съобщението казва, че дефиницията е в друг модул.
    let (stdout, code) = run(&[hole.to_str().unwrap()]);
    assert_eq!(l13_lines(&stdout), vec!["4"], "{}", stdout);
    assert!(
        stdout.contains("another module"),
        "must say where the definition lives:\n{}",
        stdout
    );
    assert_eq!(code, 1, "{}", stdout);

    // `Empty` от друг модул → чисто.
    let (stdout, code) = run(&[empty.to_str().unwrap()]);
    assert!(
        l13_lines(&stdout).is_empty(),
        "`Empty` is a passed argument:\n{}",
        stdout
    );
    assert_eq!(code, 0, "{}", stdout);

    // **R25:** при няколко файла редът пак ЗАПОЧВА с `ERROR` — иначе
    // `grep -E '^ERROR'` (както в T212 `lint-all.sh`) не вижда нищо.
    let (stdout, _) = run(&[hole.to_str().unwrap()]);
    assert!(
        stdout.lines().any(|l| l.starts_with("ERROR L13")),
        "the level must be the first token:\n{}",
        stdout
    );

    let _ = fs::remove_dir_all(&dir);
}

/// **R28 (T212, 2026-12-25):** a **local** variable must shadow a procedure of
/// the same name from another module. Before this, `hdr(0)` returned the result
/// of `Hdr()` instead of the array element — a silent, wrong answer
/// (`ColCount=1` instead of 27 in their merge).
#[test]
fn r28_local_variable_shadows_a_foreign_function() {
    const DECOY: &str = "Attribute VB_Name = \"modDecoy\"\nOption Explicit\n\
        Public Function Hdr() As String\n    Hdr = \"WHOLE HEADER\"\nEnd Function\n";
    const TESTER: &str = "Attribute VB_Name = \"modTest\"\nOption Explicit\n\
        Public Sub Try1()\n    Dim hdr As Variant\n\
        hdr = Array(\"Alpha\", \"Beta\", \"Gamma\")\n\
        Debug.Print \"UB=\" & CStr(UBound(hdr)) & \" [0]=\" & CStr(hdr(0))\nEnd Sub\n";

    let dir = std::env::temp_dir().join(format!("vba_r28_{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    let _ = fs::create_dir_all(&dir);
    let decoy = dir.join("modDecoy.bas");
    let tester = dir.join("modTest.bas");
    fs::write(&decoy, DECOY).unwrap();
    fs::write(&tester, TESTER).unwrap();

    let Some(bin) = binary() else {
        eprintln!("skipping: build the CLI first (cargo build --all-targets)");
        return;
    };
    let run = |args: &[&std::path::Path]| {
        let out = Command::new(&bin)
            .args(args)
            .arg(&tester)
            .arg("Try1")
            .output()
            .expect("run the CLI");
        (
            String::from_utf8_lossy(&out.stdout).to_string(),
            String::from_utf8_lossy(&out.stderr).to_string(),
        )
    };

    // Само modTest → Alpha (контрола).
    let (alone, _) = run(&[]);
    assert!(
        alone.contains("[0]=Alpha"),
        "control run must read the array:\n{}",
        alone
    );

    // + modDecoy → пак Alpha. Преди беше `[0]=WHOLE HEADER`.
    let (with_decoy, err) = run(&[&decoy]);
    assert!(
        with_decoy.contains("[0]=Alpha"),
        "the local variable must shadow `Hdr()`; got:\n{}{}",
        with_decoy,
        err
    );
    assert!(
        !with_decoy.contains("WHOLE HEADER"),
        "the foreign function must not win:\n{}",
        with_decoy
    );

    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn named_argument_at_its_position_is_not_a_missing_one() {
    // `Total 1, c:=3` fills positions 0 and 2; `b` is missing → L13 on line 3.
    let (stdout, code) = lint(
        "named",
        r#"Sub Main()
    Total 1, c:=3
End Sub

Private Sub Total(ByVal a As Long, ByVal b As Long, ByVal c As Long)
End Sub
"#,
    );
    assert_eq!(l13_lines(&stdout), vec!["2"], "{}", stdout);
    assert_eq!(code, 1);
}
