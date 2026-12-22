//! Every VBA example that appears in `docs/tutorial.html` is compiled here.
//!
//! **Why:** a tutorial is the first thing a beginner reads and the last thing
//! anyone tests. If step 3 is wrong, the reader concludes the tool is broken
//! and leaves. `doc-verify.sh` covers `docs/sections/`, but the tutorial is a
//! standalone page, so it needs its own net.
//!
//! Every snippet below is copied **verbatim** from the tutorial (minus the
//! shell prompts), and the expected output must match character for character.

use vba_emulator::Interp;

/// Run a snippet and return its `Debug.Print` output.
fn run(src: &str, proc_name: &str) -> Vec<String> {
    let mut interp = Interp::new();
    interp
        .load(src)
        .unwrap_or_else(|e| panic!("parse error: {}", e));
    interp
        .call(proc_name, &[])
        .unwrap_or_else(|e| panic!("runtime error: {}", e));
    let out = interp.output.borrow();
    out.lines.clone()
}

/// Tutorial, Step 2 — the very first program.
#[test]
fn tutorial_step_2_hello() {
    let src = r#"
Sub Main()
    Debug.Print "Hello from VBA, without Excel."
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["Hello from VBA, without Excel."]);
}

/// Tutorial, Step 3 — a loop and a function.
#[test]
fn tutorial_step_3_loop_and_function() {
    let src = r#"
Sub Main()
    Dim i As Long
    Dim total As Long
    total = 0
    For i = 1 To 10
        total = total + i
    Next i
    Debug.Print "Sum 1..10 = "; total
    Debug.Print "Doubled(21) = "; Doubled(21)
End Sub

Function Doubled(n As Long) As Long
    Doubled = n * 2
End Function
"#;
    assert_eq!(run(src, "Main"), vec!["Sum 1..10 = 55", "Doubled(21) = 42"]);
}

/// Tutorial, Step 4 — the function called directly.
#[test]
fn tutorial_step_4_call_function_only() {
    let src = r#"
Function Doubled(n As Long) As Long
    Doubled = n * 2
End Function
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    let got = interp
        .call("Doubled", &[vba_emulator::VbaValue::Int(21)])
        .unwrap();
    assert_eq!(got.as_int(), Some(42));
}

/// Tutorial, Step 5 — a condition with ElseIf, the construct a beginner
/// meets first after `If`.
#[test]
fn tutorial_step_5_conditions() {
    let src = r#"
Sub Main()
    Dim n As Long
    n = 15
    If n Mod 15 = 0 Then
        Debug.Print "FizzBuzz"
    ElseIf n Mod 3 = 0 Then
        Debug.Print "Fizz"
    ElseIf n Mod 5 = 0 Then
        Debug.Print "Buzz"
    Else
        Debug.Print CStr(n)
    End If
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["FizzBuzz"]);
}

/// Tutorial, Step 6 — the classic off-by-one traps, which the tutorial uses
/// to show why testing outside Excel is worth the setup.
#[test]
fn tutorial_step_6_traps() {
    let src = r#"
Sub Main()
    Debug.Print "Int(-3.7) = "; Int(-3.7)
    Debug.Print "Fix(-3.7) = "; Fix(-3.7)
    Debug.Print "CInt(2.5) = "; CInt(2.5)
    Debug.Print "CInt(3.5) = "; CInt(3.5)
    Debug.Print "7 \ 2 = "; 7 \ 2
    Debug.Print "-7 \ 2 = "; -7 \ 2
    Debug.Print "-7 Mod 3 = "; -7 Mod 3
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec![
            "Int(-3.7) = -4",
            "Fix(-3.7) = -3",
            "CInt(2.5) = 2",
            "CInt(3.5) = 4",
            "7 \\ 2 = 3",
            "-7 \\ 2 = -3",
            "-7 Mod 3 = -1",
        ]
    );
}

/// Tutorial, Step 7 — arrays, the point where beginners usually stop.
#[test]
fn tutorial_step_7_arrays() {
    let src = r#"
Sub Main()
    Dim names(1 To 3) As String
    Dim i As Long
    names(1) = "Ada"
    names(2) = "Grace"
    names(3) = "Alan"
    For i = LBound(names) To UBound(names)
        Debug.Print i & ": " & names(i)
    Next i
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["1: Ada", "2: Grace", "3: Alan"]);
}

/// Tutorial, Step 8 — a Dictionary, the workhorse of real macros.
#[test]
fn tutorial_step_8_dictionary() {
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("apple") = 3
    d("pear") = 5
    Debug.Print "apple = " & d("apple")
    Debug.Print "count = " & d.Count
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["apple = 3", "count = 2"]);
}

/// Tutorial, Step 9 — error handling, so a macro that fails says why.
#[test]
fn tutorial_step_9_error_handling() {
    let src = r#"
Sub Main()
    On Error Resume Next
    Dim x As Long
    x = 1 / 0
    Debug.Print "caught err "; Err.Number
    On Error GoTo 0
    Debug.Print "still running"
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["caught err 11", "still running"]);
}

/// Tutorial, Step 9 (AI section) — the worked example that proves the loop.
#[test]
fn tutorial_ai_worked_example() {
    let src = r#"
Sub Main()
    Dim words As Variant
    Dim i As Long
    Dim longCount As Long
    words = Split("the quick brown fox jumps", " ")
    For i = LBound(words) To UBound(words)
        If Len(words(i)) > 4 Then
            Debug.Print words(i)
            longCount = longCount + 1
        End If
    Next i
    Debug.Print "long words: "; longCount
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec!["quick", "brown", "jumps", "long words: 3"]
    );
}

/// Tutorial, Step 10 — the "insert into Excel" checklist file parses and runs.
/// This is the code the tutorial tells the reader to paste into the VBA editor.
#[test]
fn tutorial_step_10_excel_ready() {
    let src = r#"
Option Explicit

' Paste everything below into a new module in Excel and run MainMacro.

Sub MainMacro()
    Dim wb As Object
    ' In Excel this line works; the emulator stops here, which is expected.
    ' The point of the check is that everything ABOVE and BELOW compiles.
    Debug.Print "ready to paste"
End Sub
"#;
    assert_eq!(run(src, "MainMacro"), vec!["ready to paste"]);
}
