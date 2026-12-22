//! Интеграционни тестове: source → Interp → проверка на output.
//!
//! Тези тестове проверяват, че кодът, който е валиден VBA и работи в реален
//! Excel, дава същия резултат при емулатора.

use vba_emulator::Interp;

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

#[test]
fn hello_sum_1_to_10() {
    let src = std::fs::read_to_string("examples/01-basics/hello.vba")
        .expect("examples/01-basics/hello.vba");
    let lines = run(&src, "Main");
    assert_eq!(lines[0], "Sum 1..10 = 55");
    assert_eq!(lines[1], "Fizz(15): FizzBuzz");
    assert_eq!(lines[2], "Fizz(5): Buzz");
    assert_eq!(lines[3], "Fizz(7): 7");
    assert_eq!(lines[4], "Factorial(6) = 720");
    assert_eq!(lines[5], "Int(-3.7) = -4");
    assert_eq!(lines[6], "Fix(-3.7) = -3");
    assert_eq!(lines[7], "CInt(2.5) = 2");
    assert_eq!(lines[8], "CInt(3.5) = 4");
}

#[test]
fn simple_arith() {
    let src = r#"
Sub Main()
    Debug.Print 2 + 3 * 4
    Debug.Print (2 + 3) * 4
    Debug.Print 10 / 4
    Debug.Print 10 \ 4
    Debug.Print 10 Mod 4
    Debug.Print 2 ^ 10
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out, vec!["14", "20", "2.5", "2", "2", "1024"]);
}

#[test]
fn operator_precedence_vba() {
    // VBA: & (concat) е с приоритет 5, +\ е 6, сравнение е 4.
    let src = r#"
Sub Main()
    Dim x As String
    x = "a" & "b" & "c"
    Debug.Print x
    Debug.Print 1 + 2 & 3 + 4
    Debug.Print 5 > 3 And 2 < 4
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out[0], "abc");
    assert_eq!(out[1], "37");
    assert_eq!(out[2], "True");
}

#[test]
fn while_loop() {
    let src = r#"
Sub Main()
    Dim i As Long
    i = 1
    While i <= 3
        Debug.Print i
        i = i + 1
    Wend
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["1", "2", "3"]);
}

#[test]
fn do_loop_with_exit() {
    let src = r#"
Sub Main()
    Dim i As Long
    i = 0
    Do
        i = i + 1
        If i = 3 Then Exit Do
    Loop While i < 100
    Debug.Print i
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["3"]);
}

#[test]
fn if_elseif_else() {
    let src = r#"
Sub Main()
    Dim n As Long
    n = 0
    If n < 0 Then
        Debug.Print "neg"
    ElseIf n = 0 Then
        Debug.Print "zero"
    Else
        Debug.Print "pos"
    End If
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["zero"]);
}

#[test]
fn function_call_with_params() {
    let src = r#"
Sub Main()
    Debug.Print Add(3, 4)
End Sub

Function Add(a As Long, b As Long) As Long
    Add = a + b
End Function
"#;
    assert_eq!(run(src, "Main"), vec!["7"]);
}

#[test]
fn recursive_function() {
    let src = r#"
Sub Main()
    Debug.Print Fib(10)
    Debug.Print Fib(1)
    Debug.Print Fib(2)
End Sub

Function Fib(n As Long) As Long
    If n <= 2 Then
        Fib = 1
    Else
        Fib = Fib(n - 1) + Fib(n - 2)
    End If
End Function
"#;
    assert_eq!(run(src, "Main"), vec!["55", "1", "1"]);
}

#[test]
fn builtins_string_functions() {
    let src = r#"
Sub Main()
    Debug.Print Len("hello")
    Debug.Print Left("hello", 2)
    Debug.Print Right("hello", 2)
    Debug.Print Mid("hello", 2, 3)
    Debug.Print UCase("abc")
    Debug.Print LCase("ABC")
    Debug.Print Trim("  x  ")
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec!["5", "he", "lo", "ell", "ABC", "abc", "x"]
    );
}

#[test]
fn null_propagates() {
    let src = r#"
Sub Main()
    Dim x As Variant
    x = Null
    Debug.Print IsNull(x)
    Debug.Print x + 1
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out[0], "True");
    assert_eq!(out[1], "Null");
}

#[test]
fn class_module_parses() {
    // .cls файл с VERSION/BEGIN/Attribute header + Property процедури
    let src = std::fs::read_to_string("examples/04-oop/class_demo.cls")
        .expect("examples/04-oop/class_demo.cls");
    let module = vba_emulator::parser::parse(&src).expect("parse .cls");

    assert!(module.is_class, "must be recognised as a class");
    assert_eq!(module.class_name.as_deref(), Some("clsCounter"));

    use vba_emulator::ast::ProcedureKind;
    let has = |name: &str, kind: ProcedureKind, must_public: Option<bool>| {
        module.procedures.iter().any(|p| {
            p.name == name && p.kind == kind && must_public.map_or(true, |b| p.is_public == b)
        })
    };
    assert!(has("Increment", ProcedureKind::Sub, Some(true)));
    assert!(has("Count", ProcedureKind::PropertyGet, Some(true)));
    assert!(has("Count", ProcedureKind::PropertyLet, Some(true)));
    assert!(has("DoubleValue", ProcedureKind::Function, Some(false)));
    assert!(has("Report", ProcedureKind::Function, Some(true)));
}

#[test]
fn class_module_body_runs() {
    // Пълна ОО: инстанция през `New`, метод през `obj.Method`.
    let src = r#"
VERSION 1.0 CLASS
BEGIN
END
Attribute VB_Name = "clsBox"
Option Explicit

Private mValue As Long

Public Sub SetValue(ByVal v As Long)
    mValue = v
End Sub

Public Function Compute() As Long
    Compute = mValue * 2
End Function
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    // Инстанцията се създава от VBA код, защото `New clsBox` е езикова конструкция.
    let driver = r#"
Sub Drive()
    Dim b As Object
    Set b = New clsBox
    b.SetValue 21
    Debug.Print b.Compute()
End Sub
"#;
    interp.load(driver).unwrap();
    interp.call("Drive", &[]).unwrap();
    let out = interp.output.borrow().lines.clone();
    assert_eq!(out, vec!["42"]);
}

#[test]
fn class_property_is_callable_by_name() {
    // Property Get/Let се викат през инстанция (`obj.Prop` / `obj.Prop = v`).
    let src = r#"
VERSION 1.0 CLASS
BEGIN
END
Attribute VB_Name = "clsBox2"

Private mValue As Long

Public Property Get Value() As Long
    Value = mValue
End Property

Public Property Let Value(ByVal v As Long)
    mValue = v
End Property

Public Sub Seed()
    mValue = 21
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    let driver = r#"
Sub Drive()
    Dim b As Object
    Set b = New clsBox2
    b.Seed
    Debug.Print b.Value
    b.Value = 99
    Debug.Print b.Value
End Sub
"#;
    interp.load(driver).unwrap();
    interp.call("Drive", &[]).unwrap();
    let out = interp.output.borrow().lines.clone();
    assert_eq!(out, vec!["21", "99"]);
}

#[test]
fn debug_assert_passes_when_true() {
    let src = r#"
Sub Main()
    Debug.Assert 1 + 1 = 2
    Debug.Print "ok"
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out, vec!["ok"]);
}

#[test]
fn debug_assert_logs_when_false() {
    let src = r#"
Sub Main()
    Debug.Assert 1 + 1 = 3
    Debug.Print "after"
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out, vec!["[Assertion failed]", "after"]);
}

#[test]
fn new_builtins_from_vba() {
    let src = r##"
Sub Main()
    Debug.Print Replace("a-b-c", "-", "+")
    Debug.Print InStr("hello world", "world")
    Debug.Print InStrRev("a.b.c", ".")
    Debug.Print String(3, "x")
    Debug.Print Space(2) & "|"
    Debug.Print StrReverse("abc")
    Debug.Print Sgn(-42)
    Debug.Print Format(1234567, "#,##0")
    Debug.Print Format(3.14159, "0.00")
End Sub
"##;
    let out = run(src, "Main");
    assert_eq!(out[0], "a+b+c");
    assert_eq!(out[1], "7");
    assert_eq!(out[2], "4");
    assert_eq!(out[3], "xxx");
    assert_eq!(out[4], "  |");
    assert_eq!(out[5], "cba");
    assert_eq!(out[6], "-1");
    assert_eq!(out[7], "1,234,567");
    assert_eq!(out[8], "3.14");
}

#[test]
fn select_case_values() {
    let src = r#"
Sub Main()
    Dim x As Long
    x = 2
    Select Case x
        Case 1
            Debug.Print "one"
        Case 2
            Debug.Print "two"
        Case Else
            Debug.Print "other"
    End Select
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["two"]);
}

#[test]
fn select_case_range() {
    let src = r#"
Sub Main()
    Dim x As Long
    x = 7
    Select Case x
        Case 1 To 5
            Debug.Print "small"
        Case 6 To 10
            Debug.Print "medium"
        Case Else
            Debug.Print "big"
    End Select
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["medium"]);
}

#[test]
fn select_case_is() {
    let src = r#"
Sub Main()
    Dim x As Long
    x = 15
    Select Case x
        Case Is < 0
            Debug.Print "negative"
        Case Is >= 10
            Debug.Print "big"
        Case Else
            Debug.Print "small"
    End Select
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["big"]);
}

#[test]
fn type_enum_decls_ignored() {
    let src = r#"
Public Enum Color
    Red = 1
    Green = 2
    Blue = 3
End Enum

Public Type Point
    x As Double
    y As Double
End Type

Sub Main()
    Debug.Print "ok"
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["ok"]);
}

#[test]
fn dictionary_basic() {
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 10
    d.Add "b", 20
    d.Add "c", 30
    Debug.Print d.Count
    Debug.Print d.Item("a")
    Debug.Print d.Item("b")
    Debug.Print d.Exists("c")
    Debug.Print d.Exists("zzz")
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out, vec!["3", "10", "20", "True", "False"]);
}

#[test]
fn dictionary_remove() {
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add 1, "one"
    d.Add 2, "two"
    d.Remove 1
    Debug.Print d.Count
    Debug.Print d.Exists(1)
    d.RemoveAll
    Debug.Print d.Count
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["1", "False", "0"]);
}

#[test]
fn with_block_assigns_object_property() {
    let src = r#"
Sub Main()
    Dim r As Object
    Set r = Range("A1")
    With r
        .value = 42
    End With
    Debug.Print r.value
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["42"]);
}

// -----------------------------------------------------------------
// Масиви
// -----------------------------------------------------------------

#[test]
fn array_dim_1_to_n() {
    let src = r#"
Sub Main()
    Dim a(1 To 5) As Long
    Dim i As Long
    For i = 1 To 5
        a(i) = i * 10
    Next i
    Debug.Print a(1)
    Debug.Print a(3)
    Debug.Print a(5)
    Debug.Print LBound(a)
    Debug.Print UBound(a)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["10", "30", "50", "1", "5"]);
}

#[test]
fn array_dim_0_based() {
    let src = r#"
Sub Main()
    Dim a(3)
    a(0) = "zero"
    a(1) = "one"
    a(2) = "two"
    a(3) = "three"
    Debug.Print a(0)
    Debug.Print a(3)
    Debug.Print UBound(a)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["zero", "three", "3"]);
}

#[test]
fn array_of_builtin() {
    let src = r#"
Sub Main()
    Dim arr
    arr = Array(10, 20, 30, 40)
    Debug.Print arr(0)
    Debug.Print arr(3)
    Debug.Print UBound(arr)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["10", "40", "3"]);
}

#[test]
fn split_returns_real_array() {
    let src = r#"
Sub Main()
    Dim parts
    parts = Split("a,b,c", ",")
    Debug.Print UBound(parts)
    Debug.Print parts(0)
    Debug.Print parts(1)
    Debug.Print parts(2)
    Debug.Print Join(parts, "|")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2", "a", "b", "c", "a|b|c"]);
}

#[test]
fn for_each_over_array() {
    let src = r#"
Sub Main()
    Dim items
    items = Array(100, 200, 300)
    Dim total As Long
    total = 0
    Dim x
    For Each x In items
        total = total + x
    Next x
    Debug.Print total
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["600"]);
}

#[test]
fn redim_and_preserve() {
    let src = r#"
Sub Main()
    Dim a() As Long
    ReDim a(1 To 3)
    a(1) = 10
    a(2) = 20
    a(3) = 30
    ReDim Preserve a(1 To 5)
    a(4) = 40
    a(5) = 50
    Debug.Print a(1)
    Debug.Print a(5)
    Debug.Print UBound(a)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["10", "50", "5"]);
}

#[test]
fn array_2d_dim_and_index() {
    let src = r#"
Sub Main()
    Dim a(1 To 2, 1 To 3)
    a(1, 1) = 11
    a(1, 3) = 13
    a(2, 1) = 21
    a(2, 3) = 23
    Debug.Print a(1, 1)
    Debug.Print a(1, 3)
    Debug.Print a(2, 1)
    Debug.Print a(2, 3)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["11", "13", "21", "23"]);
}

#[test]
fn array_2d_is_row_major() {
    // Записваме по редове, четем по колони — проверява реда-мажорно разположение.
    let src = r#"
Sub Main()
    Dim a(1 To 2, 1 To 2)
    a(1, 1) = 1
    a(1, 2) = 2
    a(2, 1) = 3
    a(2, 2) = 4
    Debug.Print a(1, 2)
    Debug.Print a(2, 1)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2", "3"]);
}

#[test]
fn array_2d_bounds_per_dimension() {
    let src = r#"
Sub Main()
    Dim a(1 To 5, 2 To 4)
    Debug.Print LBound(a, 1)
    Debug.Print UBound(a, 1)
    Debug.Print LBound(a, 2)
    Debug.Print UBound(a, 2)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["1", "5", "2", "4"]);
}

#[test]
fn array_2d_zero_based_default() {
    // `Dim a(2, 2)` в VBA е 0-based по ДВЕТЕ размерности (3x3).
    let src = r#"
Sub Main()
    Dim a(2, 2)
    a(0, 0) = 100
    a(2, 2) = 222
    Debug.Print UBound(a, 1)
    Debug.Print UBound(a, 2)
    Debug.Print a(0, 0)
    Debug.Print a(2, 2)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2", "2", "100", "222"]);
}

#[test]
fn array_2d_filled_in_loop() {
    let src = r#"
Sub Main()
    Dim grid(1 To 3, 1 To 3) As Long
    Dim i As Long
    Dim j As Long
    For i = 1 To 3
        For j = 1 To 3
            grid(i, j) = i * 10 + j
        Next j
    Next i
    Debug.Print grid(1, 1)
    Debug.Print grid(2, 3)
    Debug.Print grid(3, 2)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["11", "23", "32"]);
}

#[test]
fn array_2d_redim_preserve_expands_last_dim() {
    let src = r#"
Sub Main()
    Dim a() As Long
    ReDim a(1 To 2, 1 To 2)
    a(1, 1) = 11
    a(2, 2) = 22
    ReDim Preserve a(1 To 2, 1 To 4)
    Debug.Print a(1, 1)
    Debug.Print a(2, 2)
    a(2, 4) = 99
    Debug.Print a(2, 4)
    Debug.Print UBound(a, 2)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["11", "22", "99", "4"]);
}

#[test]
fn array_2d_redim_preserve_rejects_first_dim_change() {
    let src = r#"
Sub Main()
    Dim a() As Long
    ReDim a(1 To 2, 1 To 2)
    ReDim Preserve a(1 To 3, 1 To 2)
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    let err = interp.call("Main", &[]).unwrap_err();
    let msg = format!("{}", err);
    assert!(msg.contains("only the last dimension"), "got: {}", msg);
}

#[test]
fn array_2d_out_of_bounds_error() {
    let src = r#"
Sub Main()
    Dim a(1 To 2, 1 To 2)
    a(3, 1) = 1
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    let err = interp.call("Main", &[]).unwrap_err();
    let msg = format!("{}", err);
    assert!(msg.contains("out of bounds"), "got: {}", msg);
}

#[test]
fn dictionary_keys_as_array() {
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "x", 1
    d.Add "y", 2
    d.Add "z", 3
    Dim ks
    ks = d.Keys
    Debug.Print UBound(ks)
    Debug.Print ks(0)
    Debug.Print ks(2)
    Debug.Print Join(ks, ",")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2", "x", "z", "x,y,z"]);
}

#[test]
fn array_out_of_bounds_error() {
    let src = r#"
Sub Main()
    Dim a(1 To 3)
    a(5) = 100
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    let err = interp.call("Main", &[]).unwrap_err();
    let msg = format!("{}", err);
    assert!(msg.contains("out of bounds"), "got: {}", msg);
}

// -----------------------------------------------------------------
// Collection
// -----------------------------------------------------------------

#[test]
fn collection_basic() {
    let src = r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add "alpha"
    c.Add "beta"
    c.Add "gamma"
    Debug.Print c.Count
    Debug.Print c.Item(1)
    Debug.Print c.Item(2)
    Debug.Print c.Item(3)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["3", "alpha", "beta", "gamma"]);
}

#[test]
fn collection_with_keys() {
    let src = r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add 100, "first"
    c.Add 200, "second"
    Debug.Print c.Item("second")
    Debug.Print c.Item("first")
    Debug.Print c.Count
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["200", "100", "2"]);
}

#[test]
fn collection_remove() {
    let src = r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add "a"
    c.Add "b"
    c.Add "c"
    c.Remove 2
    Debug.Print c.Count
    Debug.Print c.Item(1)
    Debug.Print c.Item(2)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2", "a", "c"]);
}

#[test]
fn collection_remove_by_key() {
    let src = r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add "x", "k1"
    c.Add "y", "k2"
    c.Remove "k1"
    Debug.Print c.Count
    Debug.Print c.Item("k2")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["1", "y"]);
}

#[test]
fn collection_for_each() {
    let src = r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add 10
    c.Add 20
    c.Add 30
    Dim total As Long
    total = 0
    Dim v
    For Each v In c
        total = total + v
    Next v
    Debug.Print total
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["60"]);
}

#[test]
fn collection_add_with_key() {
    let src = r#"
Sub Main()
    Dim c As Collection
    Set c = New Collection
    c.Add "a", "k_a"
    c.Add "b", "k_b"
    c.Add "c", "k_c"
    Debug.Print c.Count
    Debug.Print c.Item("k_c")
    Debug.Print c.Item(2)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["3", "c", "b"]);
}

// -----------------------------------------------------------------
// On Error
// -----------------------------------------------------------------

#[test]
fn on_error_resume_next() {
    let src = r#"
Sub Main()
    On Error Resume Next
    Dim x As Long
    x = 1
    Dim y As Long
    y = x / 0
    Debug.Print "after division by zero"
    On Error GoTo 0
    Debug.Print "done"
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out, vec!["after division by zero", "done"]);
}

#[test]
fn on_error_goto_handler() {
    let src = r#"
Sub Main()
    On Error GoTo Handler
    Dim x As Long
    x = 1 / 0
    Debug.Print "never reached"
    Exit Sub
Handler:
    Debug.Print "handler"
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["handler"]);
}

#[test]
fn err_number_and_description() {
    let src = r#"
Sub Main()
    On Error GoTo Handler
    Dim a(1 To 3) As Long
    a(10) = 999
    Exit Sub
Handler:
    Debug.Print Err.Number
    Debug.Print Err.Description
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out[0], "9");
    assert!(out[1].contains("out of bounds"), "got: {}", out[1]);
}

#[test]
fn err_clear() {
    let src = r#"
Sub Main()
    On Error Resume Next
    Dim x As Long
    x = 1 / 0
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Err.Number
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out[0], "11");
    assert_eq!(out[1], "0");
}

/// `Err.Clear` е голо (без скоби) извикване — `Stmt::CallStmt { name: "Err.Clear" }`.
/// Преди поправката то падаше в `obj.Method` клона и нищо не се изпълняваше.
/// Тук нарочно НЯМА `On Error Resume Next`, за да се види, че не гърми.
#[test]
fn err_clear_is_not_member_call() {
    let src = r#"
Sub Main()
    On Error Resume Next
    Dim x As Long
    x = 1 / 0
    On Error GoTo 0
    Err.Clear
    On Error Resume Next
    Debug.Print Err.Number
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["0"]);
}

#[test]
fn err_raise_and_clear() {
    let src = r#"
Sub Main()
    On Error GoTo Handler
    Err.Raise 5, "modTest", "custom failure"
    Exit Sub
Handler:
    Debug.Print Err.Number
    Debug.Print Err.Description
    Err.Clear
End Sub
"#;
    let out = run(src, "Main");
    assert!(out[0].starts_with('5'), "got: {}", out[0]);
    assert!(out[1].contains("custom failure"), "got: {}", out[1]);
}

#[test]
fn resume_next_skips_bad_line() {
    let src = r#"
Sub Main()
    Dim total As Long
    total = 0
    On Error Resume Next
    total = total + 10
    total = total / 0
    total = total + 5
    Debug.Print total
End Sub
"#;
    let out = run(src, "Main");
    assert_eq!(out[0], "15");
}

#[test]
fn no_handler_propagates_error() {
    let src = r#"
Sub Main()
    Dim x As Long
    x = 1 / 0
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).unwrap();
    assert!(interp.call("Main", &[]).is_err());
}

// -----------------------------------------------------------------
// Дати (OLE Automation serial) — TODO §5
// -----------------------------------------------------------------

#[test]
fn date_serial_parts() {
    let src = r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 1, 15)
    Debug.Print Year(d)
    Debug.Print Month(d)
    Debug.Print Day(d)
    Debug.Print Format(d, "yyyy-mm-dd")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2024", "1", "15", "2024-01-15"]);
}

#[test]
fn date_serial_wraps_overflow_like_vba() {
    // DateSerial(2024, 13, 1) → 2025-01-01; DateSerial(2024, 1, 0) → 2023-12-31
    let src = r#"
Sub Main()
    Debug.Print Format(DateSerial(2024, 13, 1), "yyyy-mm-dd")
    Debug.Print Format(DateSerial(2024, 1, 0), "yyyy-mm-dd")
    Debug.Print Format(DateSerial(2024, 2, 30), "yyyy-mm-dd")
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec!["2025-01-01", "2023-12-31", "2024-03-01"]
    );
}

#[test]
fn date_time_components() {
    let src = r#"
Sub Main()
    Dim t As Date
    t = TimeSerial(14, 30, 45)
    Debug.Print Hour(t)
    Debug.Print Minute(t)
    Debug.Print Second(t)
    Debug.Print Format(t, "hh:nn:ss")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["14", "30", "45", "14:30:45"]);
}

#[test]
fn date_weekday_matches_vba() {
    // 2024-01-15 е понеделник
    let src = r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 1, 15)
    Debug.Print Weekday(d)            ' vbSunday=1 → понеделник = 2
    Debug.Print Weekday(d, 2)         ' vbMonday=1 → понеделник = 1
    Debug.Print WeekdayName(Weekday(d))
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2", "1", "Monday"]);
}

#[test]
fn date_cdate_and_cdbl_roundtrip() {
    let src = r#"
Sub Main()
    Dim d As Date
    d = CDate("2024-01-15")
    Debug.Print CDbl(d)
    Debug.Print TypeName(d)
    Debug.Print Format(d, "dd.mm.yyyy")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["45306", "Date", "15.01.2024"]);
}

#[test]
fn date_add_intervals() {
    let src = r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 1, 15)
    Debug.Print Format(DateAdd("d", 10, d), "yyyy-mm-dd")
    Debug.Print Format(DateAdd("m", 1, d), "yyyy-mm-dd")
    Debug.Print Format(DateAdd("yyyy", 1, d), "yyyy-mm-dd")
    Debug.Print Format(DateAdd("q", 1, d), "yyyy-mm-dd")
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec!["2024-01-25", "2024-02-15", "2025-01-15", "2024-04-15"]
    );
}

#[test]
fn date_add_month_end_clamps() {
    // 31.01 + 1 месец → 29.02 (2024 е високосна)
    let src = r#"
Sub Main()
    Debug.Print Format(DateAdd("m", 1, DateSerial(2024, 1, 31)), "yyyy-mm-dd")
    Debug.Print Format(DateAdd("m", 1, DateSerial(2023, 1, 31)), "yyyy-mm-dd")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["2024-02-29", "2023-02-28"]);
}

#[test]
fn date_diff_intervals() {
    let src = r#"
Sub Main()
    Dim d1 As Date
    Dim d2 As Date
    d1 = DateSerial(2024, 1, 1)
    d2 = DateSerial(2024, 3, 1)
    Debug.Print DateDiff("d", d1, d2)
    Debug.Print DateDiff("m", d1, d2)
    Debug.Print DateDiff("yyyy", d1, d2)
    Debug.Print DateDiff("s", d1, DateAdd("n", 5, d1))
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["60", "2", "0", "300"]);
}

#[test]
fn date_format_tokens() {
    let src = r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 1, 5) + TimeSerial(14, 7, 9)
    Debug.Print Format(d, "yyyy-mm-dd hh:nn:ss")
    Debug.Print Format(d, "d mmm yyyy")
    Debug.Print Format(d, "dddd")
    Debug.Print Format(d, "hh:mm AM/PM")
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec!["2024-01-05 14:07:09", "5 Jan 2024", "Friday", "02:07 PM"]
    );
}

#[test]
fn date_month_names() {
    let src = r#"
Sub Main()
    Debug.Print MonthName(1)
    Debug.Print MonthName(12, True)
    Debug.Print WeekdayName(1)
    Debug.Print WeekdayName(6, True)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["January", "Dec", "Sunday", "Fri"]);
}

#[test]
fn date_compare_with_operators() {
    let src = r#"
Sub Main()
    Dim a As Date
    Dim b As Date
    a = DateSerial(2024, 1, 1)
    b = DateSerial(2024, 6, 1)
    If b > a Then Debug.Print "b is later"
    If a < b Then Debug.Print "a is earlier"
    Debug.Print b - a      ' 152 дни (2024 е високосна)
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["b is later", "a is earlier", "152"]);
}

#[test]
fn date_as_string_uses_bg_format() {
    let src = r#"
Sub Main()
    Dim d As Date
    d = DateSerial(2024, 1, 15)
    Debug.Print CStr(d)
    Debug.Print d
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["15.01.2024", "15.01.2024"]);
}

#[test]
fn now_returns_plausible_date() {
    // Now/Date/Time зависят от часовника — проверяваме само инварианти,
    // които няма да се счупят: година >= 2024, час в диапазона и
    // че Now() и Year(Now()) са консистентни.
    let src = r#"
Sub Main()
    Debug.Print Year(Now()) >= 2024
    Debug.Print Hour(Now()) >= 0
    Debug.Print Hour(Now()) <= 23
    Debug.Print Minute(Now()) <= 59
    Debug.Print TypeName(Now())
End Sub
"#;
    assert_eq!(
        run(src, "Main"),
        vec!["True", "True", "True", "True", "Date"]
    );
}

#[test]
fn date_value_and_time_value_split() {
    let src = r#"
Sub Main()
    Dim dt As Date
    dt = CDate("2024-01-15 10:30:00")
    Debug.Print Hour(dt)
    Debug.Print Hour(TimeValue(dt))
    Debug.Print Hour(DateValue(dt))
    Debug.Print Format(DateValue(dt), "yyyy-mm-dd")
End Sub
"#;
    assert_eq!(run(src, "Main"), vec!["10", "10", "0", "2024-01-15"]);
}

// -----------------------------------------------------------------
// Пълна обектна система (TODO §4)
// -----------------------------------------------------------------

/// Помощна: зарежда клас + driver в един интерпретатор.
fn run_with_class(class_src: &str, driver_src: &str, entry: &str) -> Vec<String> {
    let mut interp = Interp::new();
    interp.load(class_src).unwrap();
    interp.load(driver_src).unwrap();
    interp.call(entry, &[]).unwrap();
    let lines = interp.output.borrow().lines.clone();
    lines
}

const CLS_COUNTER: &str = r#"
VERSION 1.0 CLASS
BEGIN
END
Attribute VB_Name = "clsCounter"
Option Explicit

Private mCount As Long

Private Sub Class_Initialize()
    mCount = 100
End Sub

Public Sub Increment()
    mCount = mCount + 1
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Let Count(ByVal v As Long)
    mCount = v
End Property
"#;

#[test]
fn oo_new_and_class_initialize() {
    let driver = r#"
Sub Main()
    Dim c As Object
    Set c = New clsCounter
    Debug.Print c.Count          ' Class_Initialize → 100
    c.Increment
    c.Increment
    Debug.Print c.Count          ' 102
End Sub
"#;
    assert_eq!(
        run_with_class(CLS_COUNTER, driver, "Main"),
        vec!["100", "102"]
    );
}

#[test]
fn oo_instances_are_independent() {
    let driver = r#"
Sub Main()
    Dim a As Object
    Dim b As Object
    Set a = New clsCounter
    Set b = New clsCounter
    a.Increment
    a.Increment
    b.Increment
    Debug.Print a.Count          ' 102
    Debug.Print b.Count          ' 101
End Sub
"#;
    assert_eq!(
        run_with_class(CLS_COUNTER, driver, "Main"),
        vec!["102", "101"]
    );
}

#[test]
fn oo_property_let_and_get() {
    let driver = r#"
Sub Main()
    Dim c As Object
    Set c = New clsCounter
    c.Count = 500
    Debug.Print c.Count
    Debug.Print c.Count + 1
End Sub
"#;
    assert_eq!(
        run_with_class(CLS_COUNTER, driver, "Main"),
        vec!["500", "501"]
    );
}

#[test]
fn oo_me_reference() {
    let class_src = r#"
VERSION 1.0 CLASS
BEGIN
END
Attribute VB_Name = "clsGreeter"

Private mName As String

Public Property Let Name(ByVal v As String)
    mName = v
End Property

Public Function Greeting() As String
    Greeting = "Hello, " & mName
End Function

Public Function Twice() As String
    Twice = Greeting() & " / " & Me.Greeting()
End Function
"#;
    let driver = r#"
Sub Main()
    Dim g As Object
    Set g = New clsGreeter
    g.Name = "World"
    Debug.Print g.Greeting()
    Debug.Print g.Twice()
End Sub
"#;
    assert_eq!(
        run_with_class(class_src, driver, "Main"),
        vec!["Hello, World", "Hello, World / Hello, World"]
    );
}

#[test]
fn oo_objects_in_collection() {
    let driver = r#"
Sub Main()
    Dim coll As Collection
    Dim i As Long
    Dim c As Object
    Set coll = New Collection
    For i = 1 To 3
        Set c = New clsCounter
        c.Count = i * 10
        coll.Add c
    Next i
    For Each c In coll
        Debug.Print c.Count
    Next c
End Sub
"#;
    assert_eq!(
        run_with_class(CLS_COUNTER, driver, "Main"),
        vec!["10", "20", "30"]
    );
}

#[test]
fn oo_set_nothing() {
    let driver = r#"
Sub Main()
    Dim c As Object
    Set c = New clsCounter
    Debug.Print TypeName(c)
    Set c = Nothing
    Debug.Print TypeName(c)
End Sub
"#;
    assert_eq!(
        run_with_class(CLS_COUNTER, driver, "Main"),
        vec!["clsCounter", "Nothing"]
    );
}

#[test]
fn oo_method_with_params_and_return() {
    let class_src = r#"
VERSION 1.0 CLASS
BEGIN
END
Attribute VB_Name = "clsMath"

Private mBase As Long

Private Sub Class_Initialize()
    mBase = 10
End Sub

Public Function AddTo(ByVal x As Long) As Long
    AddTo = mBase + x
End Function

Public Sub SetBase(ByVal b As Long)
    mBase = b
End Sub
"#;
    let driver = r#"
Sub Main()
    Dim m As Object
    Set m = New clsMath
    Debug.Print m.AddTo(5)
    m.SetBase 100
    Debug.Print m.AddTo(5)
End Sub
"#;
    assert_eq!(run_with_class(class_src, driver, "Main"), vec!["15", "105"]);
}

#[test]
fn oo_class_state_persists_across_calls() {
    // Държим обекта в Dictionary между извикванията — state не се губи.
    let class_src = r#"
VERSION 1.0 CLASS
BEGIN
END
Attribute VB_Name = "clsAccum"

Private mTotal As Long

Public Sub Add(ByVal n As Long)
    mTotal = mTotal + n
End Sub

Public Property Get Total() As Long
    Total = mTotal
End Property
"#;
    let driver = r#"
Sub Main()
    Dim d As Object
    Dim a As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set a = New clsAccum
    a.Add 10
    a.Add 20
    d.Add "acc", a
    a.Add 30
    Dim got As Object
    Set got = d.Item("acc")
    Debug.Print got.Total
End Sub
"#;
    assert_eq!(run_with_class(class_src, driver, "Main"), vec!["60"]);
}

// -----------------------------------------------------------------
// Excel обектен модел (TODO §6) — Range/Cells/Worksheets върху .xlsx
// -----------------------------------------------------------------

/// Строи минимален `.xlsx` с листове „Данни“ и „Summary“.
fn sample_xlsx_bytes() -> Vec<u8> {
    use vba_emulator::excel::zip::build_zip;
    let workbook = r#"<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Данни" sheetId="1" r:id="rId1"/><sheet name="Summary" sheetId="2" r:id="rId2"/></sheets></workbook>"#;
    let rels = r#"<?xml version="1.0"?><Relationships><Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#;
    let shared = r#"<?xml version="1.0"?><sst count="2" uniqueCount="2"><si><t>Акция</t></si><si><t>Цена</t></si></sst>"#;
    let sheet1 = r#"<?xml version="1.0"?><worksheet><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>
<row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2"><v>10</v></c></row>
<row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>20.5</v></c></row>
</sheetData></worksheet>"#;
    let sheet2 = r#"<?xml version="1.0"?><worksheet><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#;
    build_zip(&[
        ("xl/workbook.xml", workbook.as_bytes()),
        ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
        ("xl/sharedStrings.xml", shared.as_bytes()),
        ("xl/worksheets/sheet1.xml", sheet1.as_bytes()),
        ("xl/worksheets/sheet2.xml", sheet2.as_bytes()),
    ])
}

/// Помощна: зарежда workbook + код, пуска `Main`, връща изхода.
fn run_with_xlsx(src: &str) -> Vec<String> {
    let mut interp = Interp::new();
    interp.load_workbook(&sample_xlsx_bytes()).unwrap();
    interp.load(src).unwrap();
    interp.call("Main", &[]).unwrap();
    let out = interp.output.borrow().lines.clone();
    out
}

#[test]
fn excel_range_value_read() {
    let src = r#"
Sub Main()
    Debug.Print Range("A1").Value
    Debug.Print Range("B2").Value
    Debug.Print Range("B3").Value
    Debug.Print Range("Z99").Value
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["Акция", "10", "20.5", ""]);
}

#[test]
fn excel_cells_and_type() {
    let src = r#"
Sub Main()
    Debug.Print Cells(3, 1).Value
    Debug.Print TypeName(Cells(3, 1).Value)
    Debug.Print Range("B2").Value + 5
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["3", "Long", "15"]);
}

#[test]
fn excel_range_value_write() {
    let src = r#"
Sub Main()
    Range("C5").Value = 123
    Range("C6").Value = "текст"
End Sub
"#;
    let mut interp = Interp::new();
    interp.load_workbook(&sample_xlsx_bytes()).unwrap();
    interp.load(src).unwrap();
    interp.call("Main", &[]).unwrap();
    let ws = interp.workbook(0).unwrap().sheet("Данни").unwrap();
    assert_eq!(
        ws.get_cell("C5").vba_value(),
        vba_emulator::VbaValue::Int(123)
    );
    assert_eq!(
        ws.get_cell("C6").vba_value(),
        vba_emulator::VbaValue::Str("текст".into())
    );
}

#[test]
fn excel_worksheets_by_name_and_index() {
    let src = r#"
Sub Main()
    Debug.Print Worksheets("Данни").Range("A1").Value
    Debug.Print Worksheets(2).Range("A1").Value
    Debug.Print Worksheets("Summary").Name
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["Акция", "7", "Summary"]);
}

#[test]
fn excel_range_2d_array() {
    // Четене на диапазон → 2D масив (1-based), както в VBA.
    let src = r#"
Sub Main()
    Dim data
    data = Range("A1:B3").Value
    Debug.Print UBound(data, 1)
    Debug.Print UBound(data, 2)
    Debug.Print data(1, 1)
    Debug.Print data(3, 2)
    Debug.Print data(2, 2)
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["3", "2", "Акция", "20.5", "10"]);
}

#[test]
fn excel_range_2d_write() {
    let src = r#"
Sub Main()
    Dim block(1 To 2, 1 To 2)
    block(1, 1) = 1
    block(1, 2) = 2
    block(2, 1) = 3
    block(2, 2) = 4
    Range("D1:E2").Value = block
End Sub
"#;
    let mut interp = Interp::new();
    interp.load_workbook(&sample_xlsx_bytes()).unwrap();
    interp.load(src).unwrap();
    interp.call("Main", &[]).unwrap();
    let ws = interp.workbook(0).unwrap().sheet("Данни").unwrap();
    assert_eq!(
        ws.get_cell("D1").vba_value(),
        vba_emulator::VbaValue::Int(1)
    );
    assert_eq!(
        ws.get_cell("E1").vba_value(),
        vba_emulator::VbaValue::Int(2)
    );
    assert_eq!(
        ws.get_cell("D2").vba_value(),
        vba_emulator::VbaValue::Int(3)
    );
    assert_eq!(
        ws.get_cell("E2").vba_value(),
        vba_emulator::VbaValue::Int(4)
    );
}

#[test]
fn excel_used_range_and_count() {
    let src = r#"
Sub Main()
    Debug.Print Worksheets("Данни").UsedRange.Rows.Count
    Debug.Print Worksheets("Данни").UsedRange.Columns.Count
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["3", "2"]);
}

#[test]
fn excel_text_and_formula() {
    let src = r#"
Sub Main()
    Debug.Print Range("B2").Text
    Debug.Print Range("B2").Formula
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["10", "10"]);
}

/// Помощна: workbook **с формула**, за да тестваме кеширане/инвалидация.
///
/// `Sheet1`:
/// ```
///   A1 = 10       B1 = 20         C1 = =A1+B1   (кеширано: 30)
///   A2 = 5        B2 = 15         C2 = =SUM(A1:B2)  (кеширано: 50)
///   D1 = 100                      E1 = =$D$1*2   (кеширано: 200)
/// ```
fn formula_xlsx_bytes() -> Vec<u8> {
    use vba_emulator::excel::zip::build_zip;
    let workbook = r#"<?xml version="1.0"?><workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let rels = r#"<?xml version="1.0"?><Relationships><Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    let sheet = r#"<?xml version="1.0"?><worksheet><sheetData>
<row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>20</v></c><c r="C1"><f>A1+B1</f><v>30</v></c><c r="D1"><v>100</v></c><c r="E1"><f>$D$1*2</f><v>200</v></c></row>
<row r="2"><c r="A2"><v>5</v></c><c r="B2"><v>15</v></c><c r="C2"><f>SUM(A1:B2)</f><v>50</v></c></row>
</sheetData></worksheet>"#;
    build_zip(&[
        ("xl/workbook.xml", workbook.as_bytes()),
        ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
        ("xl/worksheets/sheet1.xml", sheet.as_bytes()),
    ])
}

fn run_with_formula_xlsx(src: &str) -> Vec<String> {
    let mut interp = Interp::new();
    interp.load_workbook(&formula_xlsx_bytes()).unwrap();
    interp.load(src).unwrap();
    interp.call("Main", &[]).unwrap();
    let out = interp.output.borrow().lines.clone();
    out
}

// ---------------------------------------------------------------------------
// Кеширане на формули — `.Value` НЕ бива да връща старо кеширано число
// след като зависима клетка е променена (тиха грешка).
// ---------------------------------------------------------------------------

#[test]
fn formula_cached_value_is_read_before_any_write() {
    // Преди каквато и промяна кешът на Excel е верен → връщаме го.
    let src = r#"
Sub Main()
    Debug.Print Range("C1").Value      ' =A1+B1, кеширано 30
    Debug.Print Range("C2").Value      ' =SUM(A1:B2), кеширано 50
    Debug.Print Range("E1").Value      ' =$D$1*2, кеширано 200
    Debug.Print Range("C1").Formula
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "30");
    assert_eq!(lines[1], "50");
    assert_eq!(lines[2], "200");
    assert_eq!(lines[3], "=A1+B1");
}

#[test]
fn writing_a_cell_invalidates_dependent_formula_cache() {
    // **Сърцето на задачата:** `A1` участва в `C1` (=A1+B1) и `C2`
    // (=SUM(A1:B2)). След `A1 = 100` кешът им е невалиден → НЕ връщаме
    // старото 30/50 (тиха грешка), а Empty.
    let src = r#"
Sub Main()
    Debug.Print Range("C1").Value      ' 30 (валиден кеш)
    Range("A1").Value = 100
    Debug.Print Range("C1").Value      ' трябва да е Empty, не 30!
    Debug.Print Range("C2").Value      ' трябва да е Empty, не 50!
    Debug.Print Range("C1").Text       ' #STALE! (видимо)
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "30", "the cache before the change is correct");
    assert_eq!(
        lines[1], "",
        "СЛЕД промяна на A1 формулата C1 НЕ бива да връща старото 30"
    );
    assert_eq!(
        lines[2], "",
        "СЛЕД промяна на A1 формулата C2 НЕ бива да връща старото 50"
    );
    assert_eq!(
        lines[3], "#STALE!",
        ".Text visibly shows the cache is stale"
    );
}

#[test]
fn writing_unrelated_cell_keeps_formula_cache() {
    // `Z50` не участва в нито една формула → кешът остава валиден.
    let src = r#"
Sub Main()
    Range("Z50").Value = 999
    Debug.Print Range("C1").Value      ' още 30
    Debug.Print Range("C2").Value      ' още 50
    Debug.Print Range("E1").Value      ' още 200
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "30", "an unrelated change must not invalidate");
    assert_eq!(lines[1], "50");
    assert_eq!(lines[2], "200");
}

#[test]
fn absolute_reference_is_also_invalidated() {
    // `$D$1` — абсолютната референция също трябва да се разпознае.
    let src = r#"
Sub Main()
    Range("D1").Value = 7
    Debug.Print Range("E1").Value      ' трябва Empty (=" $D$1*2" е стара)
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "", "the absolute reference $D$1 also invalidates");
}

#[test]
fn writing_in_a_range_invalidates_all_dependent() {
    // Запис на диапазон `A1:B2` → всички формули, рефериращи която и да е
    // от тези клетки, стават стари.
    let src = r#"
Sub Main()
    Range("A1:B2").Value = 1
    Debug.Print Range("C1").Value      ' Empty
    Debug.Print Range("C2").Value      ' Empty
    Debug.Print Range("E1").Value      ' 200 (D1 не е пипана)
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "");
    assert_eq!(lines[1], "");
    assert_eq!(lines[2], "200", "E1 depends only on D1 - not touched");
}

#[test]
fn calculate_invalidates_all_formulas_visibly() {
    // `ws.Calculate` не може да пресметне формули (нямаме formula engine).
    // Затова маркира всички като остарели — видимо, не тихо старо число.
    let src = r#"
Sub Main()
    Debug.Print Range("C1").Value      ' 30
    Worksheets("Sheet1").Calculate
    Debug.Print Range("C1").Value      ' Empty (не 30!)
    Debug.Print Range("C2").Value      ' Empty
    Debug.Print Range("C1").Text       ' #STALE!
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "30");
    assert_eq!(lines[1], "", "after Calculate the formulas are invalid");
    assert_eq!(lines[2], "");
    assert_eq!(lines[3], "#STALE!");
}

#[test]
fn overwriting_formula_cell_replaces_it_with_value() {
    // Ако запишем стойност върху формула-клетка, формулата изчезва
    // (както в Excel) — `.Formula` вече връща стойността, а не `=A1+B1`.
    let src = r#"
Sub Main()
    Debug.Print Range("C1").Formula     ' =A1+B1 (преди)
    Range("C1").Value = 42
    Debug.Print Range("C1").Value       ' 42
    Debug.Print Range("C1").Formula     ' 42 (вече не е формула)
    Debug.Print Range("C1").Text        ' 42
End Sub
"#;
    let lines = run_with_formula_xlsx(src);
    assert_eq!(lines[0], "=A1+B1", "before the write it is a formula");
    assert_eq!(lines[1], "42");
    assert_eq!(
        lines[2], "42",
        "след записа .Formula връща стойността (както в Excel за не-формула)"
    );
    assert_eq!(lines[3], "42");
}

#[test]
fn excel_loop_over_cells() {
    let src = r#"
Sub Main()
    Dim total As Double
    Dim i As Long
    For i = 2 To 3
        total = total + Cells(i, 2).Value
    Next i
    Debug.Print total
End Sub
"#;
    assert_eq!(run_with_xlsx(src), vec!["30.5"]);
}
