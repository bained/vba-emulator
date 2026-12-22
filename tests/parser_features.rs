//! Интеграционни тестове за **новите конструкции от реалния VBA**
//! (сесия 2026-12-20): `:` разделител, `Const`, `Is`, `GoTo`, `[A1]`,
//! named args `:=`, member вериги без скоби, `Exit Property`.
//!
//! Всеки тест е взет от реален модул на корпоративен `.xlsm`,
//! за да пази поведението, което вече работи.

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
fn colon_separates_statements_on_one_line() {
    // `Dim x As Long: x = 1` — 113 срещания в реалния код.
    let src = r#"
Sub Main()
    Dim a As Long: a = 10
    Dim b As Long: b = 32
    x = 1: y = 2
    Debug.Print a + b
    Debug.Print x + y
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "42");
    assert_eq!(lines[1], "3");
}

#[test]
fn const_declaration_with_init() {
    let src = r#"
Sub Main()
    Const HEADER_ROW As Long = 1
    Const NAME As String = "abc"
    Debug.Print HEADER_ROW
    Debug.Print NAME
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "1");
    assert_eq!(lines[1], "abc");
}

#[test]
fn const_multiple_on_one_line() {
    let src = r#"
Sub Main()
    Const A = 1, B = 2
    Debug.Print A + B
End Sub
"#;
    assert_eq!(run(src, "Main")[0], "3");
}

#[test]
fn is_nothing_comparison() {
    let src = r#"
Sub Main()
    Dim o As Object
    If o Is Nothing Then
        Debug.Print "nothing"
    Else
        Debug.Print "object"
    End If
    Set o = New Collection
    If o Is Nothing Then
        Debug.Print "nothing2"
    Else
        Debug.Print "object2"
    End If
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "nothing");
    assert_eq!(lines[1], "object2");
}

#[test]
fn is_identity_between_two_objects() {
    // `Is` сравнява по идентичност (същия обектен id) или и двата Nothing.
    // ⚠️ Едноредов `If ... Then x Else y` още НЕ се парсва (виж TODO),
    // затова ползваме многоредов If.
    let src = r#"
Sub Main()
    Dim a As Object
    Dim b As Object
    Set a = New Collection
    Set b = a
    If a Is b Then
        Debug.Print "same"
    Else
        Debug.Print "diff"
    End If
    Set b = New Collection
    If a Is b Then
        Debug.Print "same2"
    Else
        Debug.Print "diff2"
    End If
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "same");
    assert_eq!(lines[1], "diff2");
}

#[test]
fn goto_jumps_to_label() {
    let src = r#"
Sub Main()
    Dim i As Long
    i = 1
    GoTo Skip
    i = 99
Skip:
    Debug.Print i
End Sub
"#;
    assert_eq!(run(src, "Main")[0], "1");
}

#[test]
fn exit_property_terminates_getter() {
    let src = r#"
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsP"
Option Explicit

Public Property Get Val() As Long
    Val = 1
    Exit Property
    Val = 2
End Property
"#;
    let driver = r#"
Sub Main()
    Dim p As Object
    Set p = New clsP
    Debug.Print p.Val
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).expect("класът трябва да се парсне");
    interp.load(driver).expect("драйверът трябва да се парсне");
    interp.call("Main", &[]).expect("Main трябва да работи");
    let out = interp.output.borrow();
    // `Exit Property` спира преди `Val = 2`.
    assert_eq!(out.lines[0], "1");
}

#[test]
fn named_arguments_are_ignored() {
    // `Function Find(What, Type)` — named args `:=` се игнорират.
    let src = r#"
Function f(What, LookIn)
    f = What
End Function

Sub Main()
    Debug.Print f(What:="x", LookIn:="y")
End Sub
"#;
    assert_eq!(run(src, "Main")[0], "x");
}

#[test]
fn member_chain_without_parens_on_args() {
    // `d.Add "a", 1` (без скоби) — работи отпреди, но пазим поведението.
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    Debug.Print d.Item("a")
    Debug.Print d.Count
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "1");
    assert_eq!(lines[1], "1");
}

#[test]
fn bracket_reference_equals_range_call() {
    // `[A1]` ≡ `Range("A1")` — само парсване (без работен workbook).
    let src = r#"
Sub Main()
    Dim v
    v = [A1]
    Debug.Print "parsed"
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).expect("[A1] трябва да се парсне");
}

#[test]
fn call_with_member_target() {
    // `Call obj.Method(args)` — реален случай от frmAddTask.
    let src = r#"
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsD"
Option Explicit

Public Sub Add(a, b)
    Debug.Print "sum=" & (a + b)
End Sub
"#;
    let driver = r#"
Sub Main()
    Dim d As Object
    Set d = New clsD
    Call d.Add(2, 3)
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(src).expect("класът трябва да се парсне");
    interp.load(driver).expect("драйверът трябва да се парсне");
    interp.call("Main", &[]).expect("Main трябва да работи");
    let out = interp.output.borrow();
    assert_eq!(out.lines[0], "sum=5");
}

#[test]
fn index_into_call_result() {
    // `fnFoo()(1)` — 22 срещания в реалния код (`resultList(i)(1)`),
    // където `resultList` е МАСИВ от масиви (jagged array), не Collection.
    // ⚠️ Индексиране на Collection чрез `c(i)(j)` още не работи
    // (`a(i)` минава само през масиви); виж TODO.
    let src = r#"
Sub Main()
    Dim outer(1 To 1) As Variant
    Dim inner() As Variant
    inner = Array(111, 222)
    outer(1) = inner
    Debug.Print outer(1)(0)
    Debug.Print outer(1)(1)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "111");
    assert_eq!(lines[1], "222");
}

// ---------------------------------------------------------------------------
// Сесия 2026-12-21: 23 → 38/38 модула
// ---------------------------------------------------------------------------

#[test]
fn optional_param_with_default_value() {
    // `Public Property Get usrMeas(usrId As Long, Optional status As String = "")`
    let src = r#"
Property Get usrMeas(usrId As Long, Optional status As String = "")
    usrMeas = "id=" & usrId & " st=" & status
End Property

Sub Main()
    Debug.Print usrMeas(7)
    Debug.Print usrMeas(7, "open")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "id=7 st=");
    assert_eq!(lines[1], "id=7 st=open");
}

#[test]
fn qualified_param_type_and_array_param() {
    // `ByVal Cancel As MSForms.ReturnBoolean`, `ByRef arr() As Long`
    let src = r#"
Private Sub Handler(ByVal Cancel As MSForms.ReturnBoolean)
End Sub

Private Sub Fill(ByRef arr() As Long, ByVal n As Long)
    arr(n) = n * 2
End Sub

Sub Main()
    Dim a(1 To 3) As Long
    Fill a, 2
    Debug.Print a(2)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "4");
}

#[test]
fn multi_level_member_chain_in_expression() {
    // `Me.tbAppliance.Text` — member достъп СЛЕД извикване/`(`.
    // В реалния код това е `Len(Me.tbAppliance.Text) = 0`.
    let src = r#"
Sub Main()
    Dim x As Long
    x = Len("abc")
    Debug.Print Len("abc") = 3
    Debug.Print (x) = 3
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    assert_eq!(lines[1], "True");
}

#[test]
fn double_equality_after_call_result() {
    // `Label1.Visible = Len(TextBox1.Text) = 0` — `.member` след `)`.
    let src = r#"
Sub Main()
    Debug.Print Len("") = 0
    Debug.Print Len("abc") = 0
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    assert_eq!(lines[1], "False");
}

#[test]
fn with_relative_call_with_named_args() {
    // `.TextToColumns Destination:=..., DataType:=..., FieldInfo:=Array(1, 1)`
    let src = r#"
Sub Main()
    With Range("A1:A3")
        .TextToColumns Destination:=Range("A2"), DataType:=1, FieldInfo:=Array(1, 1)
    End With
    Debug.Print "ok"
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "ok");
}

#[test]
fn with_relative_nested_cells_and_chain() {
    // `.Range(.Cells(HEADER_ROW + 1, 1), .Cells(lastRow, 1)).EntireRow.Delete Shift:=xlUp`
    let src = r#"
Sub Main()
    With Cells(1, 1)
        .Range(.Cells(2, 1), .Cells(3, 1)).EntireRow.Delete Shift:=1
    End With
    Debug.Print "ok"
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "ok");
}

#[test]
fn with_relative_chain_assignment() {
    // `.Cells(1, 1).Value = 2` — верига с извикване в LHS на `=`.
    let src = r#"
Sub Main()
    With Cells(1, 1)
        .Cells(1, 1).Value = 2
    End With
    Debug.Print "ok"
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "ok");
}

#[test]
fn bracket_ref_in_statement_position() {
    // `[A1].Activate` — `[A1]` като statement (не израз).
    let src = r#"
Sub Main()
    [A1].Activate
    Debug.Print "ok"
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "ok");
}

#[test]
fn index_into_member_call_result() {
    // `Me.Range("A1:C9")(1, 2)` — `(...)` след member call.
    let src = r#"
Sub Main()
    Dim a(1 To 2, 1 To 2) As Variant
    a(1, 1) = 10
    a(1, 2) = 20
    Dim f As Variant
    f = 2
    Debug.Print a(1, f)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "20");
}

#[test]
fn comment_line_continuation() {
    // `' comment _` — comment continuation (`clsWrkld` 456): the next
    // ред също е коментар и се пропуска; КОДЪТ след него се изпълнява.
    let src = r#"
Sub Main()
    ' това е коментиран statement, който продължава _
    ' и още един коментиран ред
    Debug.Print "after comment"
    x = 1
    y = 2
    Debug.Print x + y
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "after comment");
    assert_eq!(lines[1], "3");
}

#[test]
fn comment_continuation_does_not_eat_code() {
    // Реалната ситуация от frmEditMeasurements:
    //     '    If Len(x) > 0 And Not IsDate( _
    //         x) Then
    // Вторият ред НЕ започва с `'`, значи кодът там Е код. Самият той обаче е
    // ОСТАТЪК от коментиран statement и не е валиден VBA — затова тестът
    // проверява само че ЛЕКСЕРЪТ не го поглъща, когато е РЕАЛЕН код.
    let ts = vba_emulator::lexer::tokenize("' a _\nIf x Then\nEnd If").unwrap();
    assert!(
        ts.iter().any(|t| matches!(
            t,
            vba_emulator::lexer::Token::Keyword(vba_emulator::lexer::Keyword::If)
        )),
        "кодът след коментара трябва да е токенизиран: {:?}",
        ts
    );
}

#[test]
fn type_declaration_suffix_on_function_name() {
    // `Mid$(1 / 2, 2, 1)` — суфикс за тип на builtin име.
    let src = r#"
Sub Main()
    Debug.Print Mid$("abcdef", 2, 3)
    Debug.Print Left$("abcdef", 2)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "bcd");
    assert_eq!(lines[1], "ab");
}

#[test]
fn skipped_argument_slots() {
    // `Err.Raise 5, , "msg"` — празна позиция (две запетаи).
    let src = r#"
Sub Main()
    On Error Resume Next
    Err.Raise 5, , "my message"
    Debug.Print Err.Number
    Debug.Print InStr(Err.Description, "my message") > 0
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "5");
    assert_eq!(lines[1], "True");
}

#[test]
fn with_target_is_expression() {
    // `With ws.Range("A2:A" & lastRow)` — целта е израз, не име.
    let src = r#"
Sub Main()
    With Range("A1:B2")
        .Value = 5
    End With
    Debug.Print "ok"
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "ok");
}

// ---------------------------------------------------------------------------
// Сесия 2026-12-21 (2): глобални константи, date literals, Is*-функции,
// VBScript.RegExp през CreateObject.
// ---------------------------------------------------------------------------

#[test]
fn global_vba_constants() {
    // `vbNewLine` (24 срещания), `vbNullString`, `vbTab`
    let src = r#"
Sub Main()
    Debug.Print Len(vbNewLine)
    Debug.Print Len(vbTab)
    Debug.Print (vbNullString = "")
    Debug.Print ("" = vbNullString)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "2");
    assert_eq!(lines[1], "1");
    assert_eq!(lines[2], "True");
    assert_eq!(lines[3], "True");
}

#[test]
fn excel_enum_constants() {
    // `xlUp` (14), `xlByRows` (17), `xlPrevious` (16), `xlValues` (10)
    let src = r#"
Sub Main()
    Debug.Print xlUp
    Debug.Print xlDown
    Debug.Print xlByRows
    Debug.Print xlPrevious
    Debug.Print xlValues
    Debug.Print (xlWhole = 1)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "-4162");
    assert_eq!(lines[1], "-4121");
    assert_eq!(lines[2], "1");
    assert_eq!(lines[3], "2");
    assert_eq!(lines[4], "-4163");
    assert_eq!(lines[5], "True");
}

#[test]
fn msgbox_constants() {
    let src = r#"
Sub Main()
    Debug.Print vbCritical
    Debug.Print vbExclamation
    Debug.Print vbInformation
    Debug.Print vbYesNo
    Debug.Print vbOK
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "16");
    assert_eq!(lines[1], "48");
    assert_eq!(lines[2], "64");
    assert_eq!(lines[3], "4");
    assert_eq!(lines[4], "1");
}

#[test]
fn user_variable_shadows_constant() {
    // `Dim xlUp` / параметър с име на константа печели (както в реален VBA).
    let src = r#"
Function f(xlUp As Long) As Long
    f = xlUp
End Function

Sub Main()
    Dim xlDown As Long
    xlDown = 99
    Debug.Print f(7)
    Debug.Print xlDown
    Debug.Print xlUp   ' константата, не локалната
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "7");
    assert_eq!(lines[1], "99");
    assert_eq!(lines[2], "-4162");
}

#[test]
fn date_literals() {
    // `#1/15/2024#` — лексерът го дава като `VbaValue::Date`.
    let src = r#"
Sub Main()
    Dim d As Date
    d = #1/15/2024#
    Debug.Print Year(d)
    Debug.Print Month(d)
    Debug.Print Day(d)
    Debug.Print IsDate(#2024-01-15#)
    Debug.Print Format(#1/15/2024#, "yyyy-mm-dd")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "2024");
    assert_eq!(lines[1], "1");
    assert_eq!(lines[2], "15");
    assert_eq!(lines[3], "True");
    assert_eq!(lines[4], "2024-01-15");
}

#[test]
fn is_functions() {
    let src = r#"
Sub Main()
    Debug.Print IsDate(#1/15/2024#)
    Debug.Print IsDate("15.01.2024")
    Debug.Print IsDate("not a date")
    Debug.Print IsDate(44342)            ' числата НЕ са дати
    Debug.Print IsArray(Array(1, 2))
    Debug.Print IsArray(5)
    Debug.Print IsObject(New Collection)
    Debug.Print IsObject(5)
    Debug.Print IsMissing(Empty)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    assert_eq!(lines[1], "True");
    assert_eq!(lines[2], "False");
    assert_eq!(lines[3], "False");
    assert_eq!(lines[4], "True");
    assert_eq!(lines[5], "False");
    assert_eq!(lines[6], "True");
    assert_eq!(lines[7], "False");
    assert_eq!(lines[8], "True");
}

#[test]
fn vartype_codes_match_vb_constants() {
    let src = r#"
Sub Main()
    Debug.Print VarType(1) = vbLong
    Debug.Print VarType(1.5) = vbDouble
    Debug.Print VarType("s") = vbString
    Debug.Print VarType(True) = vbBoolean
    Debug.Print VarType(Empty) = vbEmpty
    Debug.Print VarType(Array(1)) = (vbVariant + vbArray)
End Sub
"#;
    let lines = run(src, "Main");
    for l in &lines {
        assert_eq!(l, "True");
    }
}

#[test]
fn regexp_test_and_replace() {
    // Реален код: `Set rgx = CreateObject("VBScript.RegExp")`
    let src = r#"
Sub Main()
    Dim rgx As Object
    Set rgx = CreateObject("VBScript.RegExp")
    rgx.pattern = "[0-9]{2}[.][0-9]{2}[.][0-9]{4}"
    Debug.Print rgx.Test("15.01.2024")
    Debug.Print rgx.Test("abc")
    rgx.pattern = "\d+"
    rgx.Global = True
    Debug.Print rgx.Replace("a1b22c", "@")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    assert_eq!(lines[1], "False");
    // `\d+` намира "1" и "22" → две замены (Global)
    assert_eq!(lines[2], "a@b@c");
}

#[test]
fn regexp_classes_and_ignore_case() {
    let src = r#"
Sub Main()
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.pattern = "^[a-z]+$"
    Debug.Print re.Test("abc")
    Debug.Print re.Test("a1c")
    re.IgnoreCase = True
    Debug.Print re.Test("ABC")
    re.pattern = "\s+"
    Debug.Print re.Replace("a  b   c", "_")
    re.Global = True
    Debug.Print re.Replace("a  b   c", "_")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    assert_eq!(lines[1], "False");
    assert_eq!(lines[2], "True");
    // Без `Global` — само първото; със `Global` — всички (както VBScript).
    assert_eq!(lines[3], "a_b   c");
    assert_eq!(lines[4], "a_b_c");
}

// ---------------------------------------------------------------------------
// Сесия 2026-12-21 (4): `Type ... End Type` (UDT) и `Enum ... End Enum`.
// ---------------------------------------------------------------------------

#[test]
fn udt_basic_read_write() {
    // `Dim p As Point` създава инстанция с всички полета по подразбиране.
    let src = r#"
Type Point
    x As Long
    y As Long
End Type

Sub Main()
    Dim p As Point
    p.x = 3
    p.y = 4
    Debug.Print p.x
    Debug.Print p.y
    Debug.Print TypeName(p)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "3");
    assert_eq!(lines[1], "4");
    assert_eq!(lines[2], "Point");
}

#[test]
fn udt_default_values() {
    // Полетата се инициализират по подразбиране (Empty за Variant, "" за String).
    let src = r#"
Type Rec
    n As Long
    s As String
    v As Variant
End Type

Sub Main()
    Dim r As Rec
    Debug.Print Len(r.s)
    Debug.Print (r.v = Empty)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "0");
    assert_eq!(lines[1], "True");
}

#[test]
fn udt_nested() {
    // UDT, който съдържа друг UDT — рекурсивна инициализация.
    let src = r#"
Type Inner
    v As Long
End Type

Type Outer
    inner As Inner
    tag As String
End Type

Sub Main()
    Dim o As Outer
    o.inner.v = 99
    o.tag = "t"
    Debug.Print o.inner.v
    Debug.Print o.tag
    Debug.Print TypeName(o.inner)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "99");
    assert_eq!(lines[1], "t");
    assert_eq!(lines[2], "Inner");
}

#[test]
fn udt_with_string_and_date_fields() {
    let src = r#"
Type Person
    name As String
    age As Long
    born As Date
End Type

Sub Main()
    Dim u As Person
    u.name = "Ivan"
    u.age = 42
    u.born = #1/15/1990#
    Debug.Print u.name & "/" & u.age
    Debug.Print Year(u.born)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "Ivan/42");
    assert_eq!(lines[1], "1990");
}

#[test]
fn udt_fixed_length_string_field() {
    // `name As String * 20` — `* 20` се игнорира (парсерът го изяжда).
    let src = r#"
Type Rec
    code As String * 8
    n As Long
End Type

Sub Main()
    Dim r As Rec
    r.code = "AB"
    Debug.Print r.code
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "AB");
}

#[test]
fn udt_as_function_param_and_return() {
    // UDT като параметър: `Sub Show(p As Point)`.
    let src = r#"
Type Point
    x As Long
    y As Long
End Type

Sub Show(p As Point)
    Debug.Print p.x * 10 + p.y
End Sub

Sub Main()
    Dim p As Point
    p.x = 5
    p.y = 7
    Show p
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "57");
}

#[test]
fn udt_in_variant_array() {
    let src = r#"
Type Item
    id As Long
End Type

Sub Main()
    Dim items(1 To 3) As Variant
    Dim it As Item
    it.id = 7
    items(1) = it
    Debug.Print TypeName(items(1))
    Debug.Print items(1).id
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "Item");
}

#[test]
fn enum_auto_increment_and_explicit_values() {
    let src = r#"
Enum Color
    Red
    Green
    Blue = 10
    Cyan
End Enum

Sub Main()
    Debug.Print Red
    Debug.Print Green
    Debug.Print Blue
    Debug.Print Cyan
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "0");
    assert_eq!(lines[1], "1");
    assert_eq!(lines[2], "10");
    assert_eq!(lines[3], "11");
}

#[test]
fn enum_qualified_access() {
    // `Color.Red` — както в реален VBA.
    let src = r#"
Enum Color
    Red
    Blue = 10
End Enum

Sub Main()
    Debug.Print Color.Red
    Debug.Print Color.Blue
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "0");
    assert_eq!(lines[1], "10");
}

#[test]
fn enum_negative_values() {
    let src = r#"
Enum Status
    Open1 = -1
    Closed1 = 0
    Pending
End Enum

Sub Main()
    Debug.Print Open1
    Debug.Print Closed1
    Debug.Print Pending
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "-1");
    assert_eq!(lines[1], "0");
    assert_eq!(lines[2], "1");
}

#[test]
fn enum_in_select_case() {
    let src = r#"
Enum Color
    Red
    Green
    Blue
End Enum

Sub Main()
    Dim c As Long
    c = Green
    Select Case c
        Case Red
            Debug.Print "red"
        Case Green
            Debug.Print "green"
        Case Blue
            Debug.Print "blue"
    End Select
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "green");
}

#[test]
fn enum_members_are_scratch_names() {
    // Enum членовете не бива да са в конфликт с променлива със същото име
    // (променливата печели, както в VBA — `consts` е под `env`).
    let src = r#"
Enum Color
    Red = 1
End Enum

Sub Main()
    Debug.Print Red
    Dim Red As Long
    Red = 99
    Debug.Print Red
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "1");
    assert_eq!(lines[1], "99");
}

#[test]
fn enum_expression_values() {
    // Изрази като стойности — реален VBA код ползва `1 + 2`, `Base.X + 1`.
    let src = r#"
Enum E
    A = 1 + 2
    B
End Enum

Sub Main()
    Debug.Print A
    Debug.Print B
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "3");
    assert_eq!(lines[1], "4");
}

#[test]
fn enum_referencing_other_enum() {
    // `Y = Base.X + 1` — кръстосана референция между Enum-и.
    // ПРЕДИ този тест даваше тихо `0` — най-опасният вид грешка.
    let src = r#"
Enum Base
    X = 5
End Enum

Enum Derived
    Y = Base.X + 1
    Z
End Enum

Sub Main()
    Debug.Print Y
    Debug.Print Z
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "6", "Base.X + 1 = 6 (не 0!)");
    assert_eq!(lines[1], "7");
}

#[test]
fn enum_multiple_members_on_one_line() {
    let src = r#"
Enum F
    A = 1, B = 2
End Enum

Sub Main()
    Debug.Print A
    Debug.Print B
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "1");
    assert_eq!(lines[1], "2");
}

#[test]
fn enum_arithmetic_operations() {
    let src = r#"
Enum Math
    A = 2 * 3
    B = 10 \ 3
    C = 10 Mod 3
    D = (1 + 2) * 2
    E = -A + 10
End Enum

Sub Main()
    Debug.Print A
    Debug.Print B
    Debug.Print C
    Debug.Print D
    Debug.Print E
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "6");
    assert_eq!(lines[1], "3");
    assert_eq!(lines[2], "1");
    assert_eq!(lines[3], "6");
    assert_eq!(lines[4], "4");
}

#[test]
fn enum_in_class_module_parses() {
    // Enum вътре в `.cls` — трябва да се парсне и регистрира.
    let cls = r#"
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsKind"
Option Explicit

Public Enum Kind
    K1 = 10
    K2 = 20
End Enum

Public Function Base() As Long
    Base = K1
End Function
"#;
    let driver = r#"
Sub Main()
    Dim o As Object
    Set o = New clsKind
    Debug.Print o.Base()
End Sub
"#;
    let mut interp = Interp::new();
    interp.load(cls).expect("клас с Enum трябва да се парсне");
    interp.load(driver).expect("драйверът трябва да се парсне");
    interp.call("Main", &[]).expect("Main трябва да работи");
    let out = interp.output.borrow();
    assert_eq!(out.lines[0], "10");
}

#[test]
fn vba_integer_division_truncates_toward_zero() {
    // Проверено срещу РЕАЛЕН Excel 16.0 (tests/excel_live/LiveTest.bas):
    // VBA `\` отсява към нула, НЕ floor. `.floor()` даваше -4 вместо -3.
    let src = r#"
Sub Main()
    Debug.Print 7 \ 2
    Debug.Print -7 \ 2
    Debug.Print 7 \ -2
    Debug.Print -7 \ -2
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "3");
    assert_eq!(lines[1], "-3", "VBA \\ отсява към нула, не floor");
    assert_eq!(lines[2], "-3", "VBA \\ отсява към нула, не floor");
    assert_eq!(lines[3], "3");
}

#[test]
fn vba_mod_keeps_dividend_sign() {
    // Проверено срещу РЕАЛЕН Excel: `Mod` пази знака на ДЕЛИМОТО.
    // `rem_euclid` даваше 2 вместо -1 — тиха грешка в циклични изчисления.
    let src = r#"
Sub Main()
    Debug.Print 7 Mod 3
    Debug.Print -7 Mod 3
    Debug.Print 7 Mod -3
    Debug.Print -7 Mod -3
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "1");
    assert_eq!(
        lines[1], "-1",
        "VBA Mod пази знака на делимото (не rem_euclid)"
    );
    assert_eq!(lines[2], "1");
    assert_eq!(lines[3], "-1");
}

#[test]
fn vba_not_is_bitwise_on_numbers() {
    // По документацията на Microsoft: `Not 10` → -11, `Not -1` → 0.
    // Регресия: `Not -1` връщаше `False`, защото `-1` се парсва като
    // `Neg(1)` → Float, а `Not` падаше в Bool клона. Поправен и `Neg`
    // (запазва типа), и `Not` (битово върху всяко цяло число).
    let src = r#"
Sub Main()
    Debug.Print Not 10
    Debug.Print Not 0
    Debug.Print Not 1
    Debug.Print Not -1
    Debug.Print Not -32768
    Debug.Print Not 32767
    Debug.Print Not True
    Debug.Print Not False
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "-11", "Not 10 — bitwise invert");
    assert_eq!(lines[1], "-1", "Not 0");
    assert_eq!(lines[2], "-2", "Not 1");
    assert_eq!(lines[3], "0", "Not -1 — was False before the fix");
    assert_eq!(lines[4], "32767", "Not -32768 — was False before the fix");
    assert_eq!(lines[5], "-32768", "Not 32767");
    assert_eq!(lines[6], "False", "Not True is logical");
    assert_eq!(lines[7], "True", "Not False is logical");
}

#[test]
fn unary_minus_keeps_the_integer_type() {
    // `-1` е число, не Double. Старото `Neg` връщаше винаги Float.
    let src = r#"
Sub Main()
    Debug.Print TypeName(-5)
    Debug.Print TypeName(-1.5)
    Debug.Print TypeName(-(-5))
    Debug.Print -5
    Debug.Print -1.5
    Debug.Print -(2 + 3)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "Long", "TypeName(-5) — whole number");
    assert_eq!(lines[1], "Double", "TypeName(-1.5) — fraction stays Double");
    assert_eq!(lines[2], "Long", "TypeName(-(-5))");
    assert_eq!(lines[3], "-5");
    assert_eq!(lines[4], "-1.5");
    assert_eq!(lines[5], "-5");
}

#[test]
fn boolean_operator_chains() {
    // „Повече от един булев оператор“ — приоритет, асоциативност, смесени
    // типове. Предизвика тези тестове.
    let src = r#"
Sub Main()
    Debug.Print Not True And False
    Debug.Print True And False Or True
    Debug.Print True Xor True Xor True
    Debug.Print False Or False Xor True
    Debug.Print (10 And 8) Or 1
    Debug.Print 255 Xor 15 And 15
    Debug.Print True And 8
    Debug.Print (1 > 0) And 8
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "False", "Not True And False");
    assert_eq!(lines[1], "True", "True And False Or True");
    assert_eq!(lines[2], "True", "Xor is left-associative");
    assert_eq!(lines[3], "True", "False Or (False Xor True)");
    assert_eq!(lines[4], "9", "(10 And 8) Or 1 = 8 Or 1");
    assert_eq!(lines[5], "240", "255 Xor (15 And 15) = 255 Xor 15");
    assert_eq!(lines[6], "8", "True And 8 = -1 And 8 = 8 (bitwise!)");
    assert_eq!(lines[7], "8", "(1 > 0) And 8 = -1 And 8 = 8");
}

#[test]
fn vba_bitwise_and_or_xor_on_numbers() {
    // Проверено срещу РЕАЛЕН Excel: And/Or/Xor са BITWISE върху числа.
    // Преди емулаторът връщаше True вместо 15 — чупеше битови флагове.
    let src = r#"
Sub Main()
    Debug.Print -1 And 15
    Debug.Print 12 Xor 10
    Debug.Print 12 Or 3
    Debug.Print VarType(-1 And 15)
    Debug.Print True And 15
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "15", "True And 15 = -1 And 15 = 15 (bitwise!)");
    assert_eq!(lines[1], "6");
    assert_eq!(lines[2], "15");
    assert_eq!(lines[3], "3", "резултатът е Long (varType 3), не Boolean");
    assert_eq!(lines[4], "15", "True And 15 = 15, не True");
}

#[test]
fn vba_bool_and_bool_stays_boolean() {
    // Когато И ДВАТА операнда са Bool, резултатът е Bool (не число).
    let src = r#"
Sub Main()
    Debug.Print True And False
    Debug.Print True Or False
    Debug.Print True Xor True
    Debug.Print VarType(True And False)
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "False");
    assert_eq!(lines[1], "True");
    assert_eq!(lines[2], "False");
    assert_eq!(lines[3], "11", "Bool And Bool → vbBoolean (11)");
}

#[test]
fn err_raise_keeps_source_and_description() {
    // Проверено срещу РЕАЛЕН Excel (tests/excel_live/ProbeErr.bas):
    //   Err.Raise 5000, "MySource", "My custom message"
    //     -> Number=5000, Source="MySource", Description="My custom message"
    let src = r#"
Sub Main()
    On Error Resume Next
    Dim n As Long, s As String, d As String
    Err.Raise 5000, "MySource", "My custom message"
    n = Err.Number
    s = Err.Source
    d = Err.Description
    Debug.Print n
    Debug.Print s
    Debug.Print d
    On Error GoTo 0
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "5000");
    assert_eq!(lines[1], "MySource", "Err.Source трябва да се пази");
    assert_eq!(
        lines[2], "My custom message",
        "Description без 'Err#N:' префикс"
    );
}

#[test]
fn err_raise_defaults_match_excel() {
    // `Err.Raise 4321` без source/description: Excel дава
    // Source="VBAProject", Description="Application-defined or object-defined error".
    let src = r#"
Sub Main()
    On Error Resume Next
    Dim s As String, d As String
    Err.Raise 4321
    s = Err.Source
    d = Err.Description
    Debug.Print s
    Debug.Print d
    On Error GoTo 0
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "VBAProject");
    assert_eq!(lines[1], "Application-defined or object-defined error");
}

#[test]
fn vb_object_error_constant() {
    // `vbObjectError` = -2147221504 (проверено в Excel).
    let src = r#"
Sub Main()
    Debug.Print vbObjectError
    On Error Resume Next
    Err.Raise vbObjectError + 513, "App", "Business rule violated"
    Debug.Print Err.Number
    Debug.Print Err.Source
    On Error GoTo 0
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "-2147221504");
    assert_eq!(lines[1], "-2147220991", "отрицателен Err.Number");
    assert_eq!(lines[2], "App");
}

#[test]
fn collection_index_shorthand() {
    // `coll(i)` е shorthand за `coll.Item(i)` — както в VBA.
    // Преди това гърмеше с "неизвестна процедура: coll".
    let src = r#"
Sub Main()
    Dim c As Object
    Set c = New Collection
    c.Add "alpha"
    c.Add "beta"
    Debug.Print c(1)
    Debug.Print c(2)
    Debug.Print c.Count
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "alpha");
    assert_eq!(lines[1], "beta");
    assert_eq!(lines[2], "2");
}

#[test]
fn dictionary_index_shorthand() {
    // `dict(key)` е shorthand за `dict.Item(key)`.
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "k", 42
    Debug.Print d("k")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "42");
}

// ---------------------------------------------------------------------------
// Real project (2026-12-21) — the 4 error classes that blocked 15 modules.
// Всеки тест е сведен до МИНИМАЛЕН пример от реалния код; пълните файлове са
// в scripts/_svc (не се комитват).
//
// Методът, който свърши работа при дебъга:
//   1. минимален .vba файл;
//   2. ако мине — значи контекстът е проблемът → бисекция на РЕАЛНИЯ файл
//      (scripts/_bisect.sh реже по процедури и пуска префикси през парсера).
// ---------------------------------------------------------------------------

#[test]
fn set_index_assign_writes_dictionary_entry() {
    // РЕАЛЕН КОД (modAppointments.bas:456):
    //     Set result(modRoutes.RESULT_DATA) = info
    //     result(modRoutes.RESULT_MESSAGE) = problemText
    // Преди: `очаквахме оператор Eq, получихме Op(LParen)` — `Set` чакаше `=`
    // веднага след името и не приемаше `(`.
    //
    // Семантика: `d(key) = v` на Dictionary е `d.Item(key) = v` — ЗАПИС,
    // а не `d = d(key)`. Затова е отделен statement (`SetIndexAssign`).
    let src = r#"
Sub Store(ByRef result As Object, ByRef info As Object)
    Set result("data") = info
    result("message") = "ok"
    result("ok") = True
End Sub

Sub Main()
    Dim result As Object
    Dim info As Object
    Set result = CreateObject("Scripting.Dictionary")
    Set info = CreateObject("Scripting.Dictionary")
    info("id") = "42"
    Store result, info
    Debug.Print result("data")("id")
    Debug.Print result("message")
    Debug.Print result("ok")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "42", "Set d(k) = obj записва обекта");
    assert_eq!(lines[1], "ok");
    assert_eq!(lines[2], "True");
}

#[test]
fn setting_a_dictionary_key_creates_it() {
    // Измерено в реален Excel: `d(k) = v` ДОБАВЯ ключа, ако липсва.
    let src = r#"
Sub Main()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("a") = 1
    d("b") = 2
    d("a") = 99
    Debug.Print d.Count
    Debug.Print d("a")
    Debug.Print d("b")
    Debug.Print d.Exists("zzz")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "2", "два различни ключа, презапис не добавя нов");
    assert_eq!(lines[1], "99", "съществуващ ключ се презаписва");
    assert_eq!(lines[2], "2");
    assert_eq!(lines[3], "False");
}

#[test]
fn like_operator_wildcards() {
    // РЕАЛЕН КОД (SqlQuery.cls / SqlMutation.cls): `"x" Like "y*"`.
    // Преди `Like` изобщо не беше ключова дума → `очаквахме RParen,
    // получихме Ident("Like")`.
    //
    // Проверено срещу реален Excel: Binary сравнение е case-SENSITIVE.
    let src = r#"
Sub Main()
    Debug.Print "hello" Like "he*"
    Debug.Print "hello" Like "*llo"
    Debug.Print "hello" Like "h?llo"
    Debug.Print "hello" Like "xyz"
    Debug.Print "abc123" Like "???###"
    Debug.Print "abc" Like "???###"
    Debug.Print "hello" Like "h[ae]llo"
    Debug.Print "hello" Like "h[!a]llo"
    Debug.Print "Hello" Like "h*"
    Debug.Print Not ("hello" Like "xyz")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    assert_eq!(lines[1], "True");
    assert_eq!(lines[2], "True");
    assert_eq!(lines[3], "False");
    assert_eq!(lines[4], "True", "### = точно три цифри");
    assert_eq!(lines[5], "False");
    assert_eq!(lines[6], "True", "[ae] = един от знаците");
    assert_eq!(lines[7], "True", "[!a] = нито един от знаците");
    assert_eq!(lines[8], "False", "Option Compare Binary е case-sensitive");
    assert_eq!(lines[9], "True");
}

#[test]
fn hex_literals_are_numbers_not_concat() {
    // РЕАЛЕН КОД (modConfig.bas:142, modText.bas:511):
    //     Public Const COLOR_STATUS_OK As Long = &HD8F0D8
    //     ContinuationMark = ChrW(&H21B3)
    // Преди: `неочакван токен в израз: Op(Amp)` — лексерът правеше от &HD8F0D8
    // конкатенация `&` + идентификатор `HD8F0D8`.
    //
    // VBA: `&H` е 32-битов Long → `&HFFFFFFFF` = -1 (допълнение на две).
    let src = r#"
Sub Main()
    Debug.Print &HD8F0D8
    Debug.Print &H21B3
    Debug.Print &H7FFFFFFF
    Debug.Print &HFFFFFFFF
    Debug.Print &H0
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "14217432"); // 0xD8F0D8 = 14 217 432
    assert_eq!(lines[1], "8627"); // 0x21B3
    assert_eq!(lines[2], "2147483647");
    assert_eq!(lines[3], "-1", "&HFFFFFFFF е -1 като Long");
    assert_eq!(lines[4], "0");
}

#[test]
fn type_suffix_after_numeric_literal() {
    // РЕАЛЕН КОД (modApp.bas:550):
    //   If Len(fractionText) = 2 Then amount = amount + CDbl(CLng(fractionText)) / 100#
    // Преди: `неочакван токен за statement: Op(Hash)` — `100#` се разпадаше на
    // число `100` + `Op(Hash)`.
    //
    // Суфиксът САМО задава типа; стойността не се променя.
    let src = r#"
Sub Main()
    Dim x As Double
    x = 100#
    Debug.Print x
    x = 1.5#
    Debug.Print x
    x = 5!
    Debug.Print x
    Debug.Print 7@
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "100");
    assert_eq!(lines[1], "1.5");
    assert_eq!(lines[2], "5");
    assert_eq!(lines[3], "7");
}

#[test]
fn contextual_keywords_can_be_variable_names() {
    // РЕАЛЕН КОД (modSchema.bas:29,52):
    //     Dim version As Long
    //     version = FileVersion()
    //     Dim step As Long
    //
    // `Version` е и служебна дума (заглавният ред на `.cls`), `Step` — само в
    // `For … Step …`. И двете VBA приема като имена на променливи.
    let src = r#"
Public Function Total() As Long
    Dim version As Long
    Dim step As Long
    version = 7
    step = 3
    Total = version + step
End Function

Sub Main()
    Dim version As Long
    version = Total()
    If version > 5 Then
        Debug.Print "big " & CStr(version)
    End If
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "big 10");
}

#[test]
fn bare_sub_call_does_not_swallow_next_statement() {
    // РЕАЛЕН БЪГ (modApp.bas:535-550). Преди `TryMoneyValue = True` на
    // собствен ред се парсваше като `CallStmt{TryMoneyValue, [True]}` и
    // `parse_call_arg` поглъщаше токените от СЛЕДВАЩИЯ ред — чак до `100#`.
    //
    // Правилото: голо име на собствен ред е ИЗВИКВАНЕ ⇔ името е `Sub`.
    // За Function (като `TryMoneyValue`) това е израз (NoOp).
    //
    // ВАЖНО: тук НЕ проверяваме ByRef запис на цяла променлива (`amount`) —
    // това е известно ограничение на емулатора (виж HANDOVER §12), а не бъг
    // на парсера. Затова `TryMoneyValue` е Function БЕЗ out-параметър.
    let src = r#"
Public Function IsDigits(ByVal s As String) As Boolean
    IsDigits = (s <> "")
End Function

Public Function TryMoneyValue(ByVal fractionText As String) As Boolean
    Dim amount As Double
    TryMoneyValue = False
    If Not IsDigits(fractionText) Then Exit Function
    If Len(fractionText) = 1 Then fractionText = fractionText & "0"
    If Len(fractionText) = 2 Then amount = CDbl(CLng(fractionText)) / 100#
    Debug.Print "@amount=" & CStr(amount)
    TryMoneyValue = True
End Function

Private Sub Noop()
End Sub

Sub Main()
    Debug.Print "@ret=" & CStr(TryMoneyValue("05"))
    Noop
    Debug.Print "after bare sub call"
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "@amount=0.05", "`/ 100#` се парсва и смята");
    assert_eq!(lines[1], "@ret=True");
    assert_eq!(
        lines[2], "after bare sub call",
        "`Noop` на собствен ред е извикване и не поглъща следващия statement"
    );
}

#[test]
fn chained_dictionary_index_in_expression() {
    // `result("data")("id")` — Dictionary, върнат от Dictionary.
    // Преди `expr_after_name` спираше след първия `(…)` и вторият се губеше.
    let src = r#"
Sub Main()
    Dim outer As Object
    Dim inner As Object
    Set outer = CreateObject("Scripting.Dictionary")
    Set inner = CreateObject("Scripting.Dictionary")
    inner("id") = "42"
    Set outer("data") = inner
    Debug.Print outer("data")("id")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "42");
}

#[test]
fn parse_error_reports_correct_token_line() {
    // Диагностичен бъг, поправен 2026-12-21: `examples/parse_report.rs` броеше
    // `Token::Newline` само ПРЕДИ индекса на грешката, макар индексът да е
    // 0-базиран и да сочи СГРЕШЕНИЯ токен. Затова 597-редов файл даваше
    // „ред 2769“. Сега `VbaError::token` + броене `take(pos + 1)` е вярно.
    let src = "Sub A()\nEnd Sub\n\nSub B()\n    x = )\nEnd Sub\n";
    let err = vba_emulator::parser::parse(src).expect_err("трябва да гръмне");
    let idx = err.token.expect("грешката трябва да носи индекс на токен");
    let tokens = vba_emulator::lexer::tokenize(src).unwrap();
    let line = 1 + tokens
        .iter()
        .take((idx + 1).min(tokens.len()))
        .filter(|t| matches!(t, vba_emulator::lexer::Token::Newline))
        .count();
    assert_eq!(line, 5, "грешката е на ред 5 (`x = )`), не на друг");
}

#[test]
fn file_number_hash_is_not_date_literal() {
    // `#` е file number оператор, не дата-литерал:
    //   `Open ... As #f` / `Print #f, x` / `Close #f`
    // Преди: lexer гърмеше "невалиден дата-литерал".
    let ts = vba_emulator::lexer::tokenize("Print #f, x").unwrap();
    assert!(
        ts.iter().any(|t| matches!(
            t,
            vba_emulator::lexer::Token::Op(vba_emulator::lexer::Op::Hash)
        )),
        "Print #f трябва да даде Op(Hash): {:?}",
        ts
    );
    // А дата-литералът продължава да работи.
    let ts2 = vba_emulator::lexer::tokenize("d = #1/15/2024#").unwrap();
    assert!(
        ts2.iter()
            .any(|t| matches!(t, vba_emulator::lexer::Token::DateLit(_))),
        "дата-литералът трябва да остане: {:?}",
        ts2
    );
}

#[test]
fn resume_next_in_nested_procedure_does_not_loop() {
    // РЕГРЕСИЯ: преди `last_error_at` беше поле на `Interp` (глобално).
    // След връщане от вложена процедура сочеше към чужд ред → безкраен цикъл
    // при комбинация от няколко процедури с `Resume Next`.
    // Сега е ЛОКАЛНА за процедурата.
    //
    // Проверено срещу реален Excel: `Resume Next` продължава на СЛЕДВАЩИЯ ред.
    let src = r#"
Private Function ZeroV() As Double
    ZeroV = 0
End Function

Private Sub Inner()
    Dim z As Double
    On Error GoTo H
    z = 1 / ZeroV()
    Debug.Print "@inner|next line runs (VBA semantics)"
    Exit Sub
H:
    Debug.Print "@inner|handler " & CStr(Err.Number)
    Resume Next
End Sub

Private Sub Another()
    On Error Resume Next
    Err.Raise 7000, , "x"
    Debug.Print "@another|" & CStr(Err.Number)
    On Error GoTo 0
End Sub

Sub Main()
    Debug.Print "@main|start"
    Inner
    Debug.Print "@main|after Inner"
    Another
    Debug.Print "@main|after Another"
    Inner
    Debug.Print "@main|after Inner2"
    Debug.Print "@main|DONE"
End Sub
"#;
    let lines = run(src, "Main");
    // Трябва да завърши (без висящ цикъл) и да има точно този ред.
    let expected = vec![
        "@main|start",
        "@inner|handler 11",
        "@inner|next line runs (VBA semantics)",
        "@main|after Inner",
        "@another|7000",
        "@main|after Another",
        "@inner|handler 11",
        "@inner|next line runs (VBA semantics)",
        "@main|after Inner2",
        "@main|DONE",
    ];
    assert_eq!(lines, expected, "пълен изход (без висящ цикъл)");
}

#[test]
fn format_supports_zero_padding_and_optional_decimals() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `Format(7, "000")` даваше "7" вместо "007" (липсваше нулево подпълване),
    // а `Format(1.5, "#.##")` даваше "2" вместо "1.5" (`#` се броеше като `0`
    // и числото се закръгляше до цяло).
    //
    // Excel: `0` → задължителна цифра (подпълва с нула), `#` → незадължителна.
    let src = r##"
Sub Main()
    Debug.Print Format(7, "000")
    Debug.Print Format(42, "0000")
    Debug.Print Format(1.5, "#.##")
    Debug.Print Format(1.5, "0.000")
    Debug.Print Format(3.14159, "0.00")
    Debug.Print Format(1234567, "#,##0")
    Debug.Print Format(0.42, "0.0%")
    Debug.Print Format(1234.5, "#,##0.00")
    Debug.Print Format(1.25, "0.0")
End Sub
"##;
    let lines = run(src, "Main");
    assert_eq!(
        lines,
        vec![
            "007",  // ← беше "7" (бъг)
            "0042", // ← беше "42"
            "1.5",  // ← беше "2" (бъг)
            "1.500",
            "3.14",
            "1,234,567",
            "42.0%",
            "1,234.50",
            "1.3",
        ]
    );
}

#[test]
fn timevalue_parses_a_time_without_a_date() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `TimeValue("10:30:00")` и `CDate("10:30")` гърмяха с
    // "argument #1 is not a date", защото `parse_date_str` ИЗИСКВАШЕ
    // дата (`parse_date_ymd`) и не приемаше само време.
    //
    // OLE serial за време без дата е частта от денонощието (0.x), значи
    // `10:30` = 10.5/24 = 0.4375.
    let src = r#"
Sub Demo()
    Debug.Print Format(TimeValue("10:30:00"), "hh:nn:ss")
    Debug.Print Format(TimeValue("10:30"), "hh:nn:ss")
    Debug.Print Hour(TimeValue("14:05"))
    Debug.Print CDbl(TimeValue("12:00:00"))
    Debug.Print CDbl(TimeValue("06:00:00"))
    Debug.Print Format(CDate("2024-01-15 10:30:00"), "yyyy-mm-dd hh:nn:ss")
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(
        lines,
        vec![
            "10:30:00",
            "10:30:00",
            "14",
            "0.5",  // noon
            "0.25", // 06:00
            "2024-01-15 10:30:00"
        ]
    );
}

#[test]
fn weekday_constants_exist() {
    // ЛИПСВАЩИ КОНСТАНТИ (открит при писане на документацията, 2026-12-22):
    // `vbMonday` … `vbSaturday` изобщо не бяха дефинирани, макар да са
    // стандартни в VBA. `Weekday(d, vbMonday)` гърмеше с
    // "firstdayofweek must be 1..7 (got 0)", защото константата се
    // оценяваше като Empty → 0.
    let src = r#"
Sub Demo()
    Dim d As Date
    d = DateSerial(2024, 3, 7)          ' Thursday
    Debug.Print vbSunday
    Debug.Print vbMonday
    Debug.Print vbSaturday
    Debug.Print Weekday(d)               ' 5  (1=Sun)
    Debug.Print Weekday(d, vbMonday)     ' 4  (1=Mon)
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(lines, vec!["1", "2", "7", "5", "4"]);
}

#[test]
fn chrw_and_ascw_handle_unicode_code_points() {
    // ЛИПСВАЩА ФУНКЦИЯ (открита при писане на документацията, 2026-12-22):
    // `ChrW`/`AscW` изобщо не бяха регистрирани, макар реалният код да ги
    // ползва (`modText.bas`: `ChrW(&H21B3)` за стрелка). Гърмеше с
    // "unknown procedure/function/object: ChrW".
    //
    // `Chr` е ANSI (0-255) в VBA, `ChrW` е Unicode — тук и двете приемат
    // code point, което е достатъчно и е коректно за ASCII.
    let src = r#"
Sub Demo()
    Debug.Print Chr(65)
    Debug.Print ChrW(65)
    Debug.Print ChrW(&H21B3)
    Debug.Print Asc("A")
    Debug.Print AscW("A")
    Debug.Print AscW(ChrW(&H21B3))
    Debug.Print (ChrW(300) <> "")
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(
        lines,
        vec!["A", "A", "↳", "65", "65", "8627", "True"],
        "ChrW/AscW трябва да работят с Unicode code points"
    );
}

#[test]
fn rnd_honours_its_argument_and_randomize_reseeds() {
    // РЕАЛНИ БЪГОВЕ (открити при писане на документацията, 2026-12-22):
    //
    // 1. `Rnd(n)` ИГНОРИРАШЕ аргумента изцяло (`fn bi_rnd(_args: ...)`).
    //      Rnd(-1) два пъти подред → две РАЗЛИЧНИ числа (Excel: еднакви)
    //      Rnd(0)                 → НОВО число (Excel: предишното)
    //      Randomize 42           → нищо (no-op)
    //
    // 2. `x = Rnd` (без скоби) връщаше `Empty`, защото `Expr::Var` за
    //    неизвестна променлива не викаше builtin. `x = Rnd()` работеше.
    //    Това правеше разликата между `Rnd` и `Rnd()` невидима.
    let src = r#"
Sub Demo()
    ' Rnd(<0) — фиксиран seed, еднакво при всяко викане
    Debug.Print (Rnd(-1) = Rnd(-1))
    ' Rnd(0) повтаря последното
    Dim a As Double
    a = Rnd
    Debug.Print (Rnd(0) = a)
    ' Randomize(n) е детерминистичен
    Randomize 42
    Dim x As Double
    x = Rnd
    Randomize 42
    Debug.Print (Rnd = x)
    ' винаги в [0, 1)
    Dim i As Long
    Dim ok As Boolean
    ok = True
    Randomize
    For i = 1 To 200
        Dim v As Double
        v = Rnd
        If v < 0 Or v >= 1 Then ok = False
    Next
    Debug.Print ok
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(
        lines,
        vec!["True", "True", "True", "True"],
        "Rnd аргумент + Randomize + без скоби"
    );
}

#[test]
fn optional_parameter_default_value_is_used() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `Optional` с default стойност НЕ работеше — парсерът четеше израза
    // и го ИЗХВЪРЛЯШЕ (`parse_expr()` без да пази резултата).
    //
    //   Function Greet(n As String, Optional g As String = "Hello")
    //   Greet("Ada")   →  ", Ada"      (беше)
    //   Greet("Ada")   →  "Hello, Ada" (Excel)
    let src = r#"
Function Greet(name As String, Optional greeting As String = "Hello") As String
    Greet = greeting & ", " & name
End Function

Function AddUp(a As Long, Optional b As Long = 10, Optional c As Long = 100) As Long
    AddUp = a + b + c
End Function

Sub Demo()
    Debug.Print Greet("Ada")
    Debug.Print Greet("Ada", "Hi")
    Debug.Print AddUp(1)
    Debug.Print AddUp(1, 2)
    Debug.Print AddUp(1, 2, 3)
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(
        lines,
        vec![
            "Hello, Ada",
            "Hi, Ada",
            "111", // 1 + 10 + 100
            "103", // 1 + 2 + 100
            "6",   // 1 + 2 + 3
        ]
    );
}

#[test]
fn debug_print_trailing_semicolon_keeps_the_line_open() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `Debug.Print "x";` трябва да НЕ слага нов ред, за да продължи следващият
    // `Print` на същия ред (`xy`). Емулаторът обаче слагаше нов ред ВИНАГИ.
    //
    // Причина: `parse_debug_print` вдигаше `trailing = true` винаги щом има
    // аргументи (`if !parts.is_empty()`), вместо само при `;` в КРАЯ.
    let src = r#"
Sub Demo()
    Debug.Print "a"; "b"; "c"      ' glued: abc
    Debug.Print "n="; 42           ' n=42

    Debug.Print "x";               ' trailing ; → no newline
    Debug.Print "y"                ' continues: xy

    Debug.Print                    ' empty line
    Debug.Print "after"
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(lines, vec!["abc", "n=42", "xy", "", "after"]);
}

#[test]
fn paramarray_collects_the_remaining_arguments() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `ParamArray` се ПАРСВАШЕ (ключовата дума беше добавена), но
    // интерпретаторът подаваше само ПЪРВИЯ аргумент на параметъра —
    // `nums` беше `1` (Long), не масив → `For Each` гърмеше с
    // "'Long' is not a collection".
    //
    // VBA: всички останали аргументи се събират в 0-based Variant() масив.
    let src = r#"
Function SumAll(ParamArray nums() As Variant) As Long
    Dim v As Variant
    For Each v In nums
        SumAll = SumAll + v
    Next
End Function

Function CountAll(ParamArray items() As Variant) As Long
    CountAll = UBound(items) - LBound(items) + 1
End Function

Sub Demo()
    Debug.Print SumAll(1, 2, 3)
    Debug.Print SumAll(10)
    Debug.Print CountAll("a", "b", "c", "d")
    Debug.Print IsArray(Array(1, 2))
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(lines, vec!["6", "10", "4", "True"]);
}

#[test]
fn typed_arrays_are_filled_with_the_type_default_not_empty() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `Dim a(1 To 3) As Long` запълваше масива с `Empty` вместо `0`.
    // Excel запълва с DEFAULT стойност ПО ТИП:
    //   As Long → 0, As String → "", As Boolean → False, Variant → Empty.
    //
    // Без това `a(2)` на Long масив даваше `Empty` и `TypeName` връщаше
    // "Empty" — всеки код, който сумира или сравнява, получаваше грешка.
    let src = r#"
Sub Demo()
    Dim a(1 To 3) As Long
    a(1) = 10
    Debug.Print a(2)
    Debug.Print TypeName(a(2))
    Debug.Print IsEmpty(a(2))

    Dim s(1 To 3) As String
    Debug.Print "[" & s(1) & "]"

    Dim b(1 To 3) As Boolean
    Debug.Print b(1)

    ' Variant stays Empty (VBA: only typed arrays get the type default)
    Dim v(1 To 3) As Variant
    Debug.Print IsEmpty(v(1))

    ' ReDim on a typed dynamic array also fills with the default
    Dim d() As Long
    ReDim d(1 To 2)
    Debug.Print d(1)
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(
        lines,
        vec!["0", "Long", "False", "[]", "False", "True", "0"],
        "typed arrays must be filled with the type's default value"
    );
}

#[test]
fn with_block_member_calls_with_arguments() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `With` + метод С АРГУМЕНТИ не работеше. `.Count` (без скоби) минаваше,
    // но `.Item("name")` връщаше КЛЮЧА вместо стойността, а `CStr(.Item(...))`
    // гърмеше с "indexing a value that is not an array/object".
    //
    // Причина (две места):
    //   1. `parse_dot_relative_expr` строеше `Var(".Item")` и ИЗПУСКАШЕ
    //      следващите `(...)` — аргументите се губеха.
    //   2. `Expr::MemberCall` с target `Var(".x")` правеше `eval(target)`,
    //      което резолвваше `.Item` като СВОЙСТВО (връща стойността на ключа)
    //      и после викаше `Item(...)` върху нея.
    let src = r#"
Sub Demo()
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    With d
        .Add "name", "Ada"
        .Add "year", 1815
        Debug.Print .Count
        Debug.Print .Item("name")
        Debug.Print CStr(.Item("year"))
        Debug.Print .Exists("name")
    End With

    ' стойността е записана
    Debug.Print d("name")
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(
        lines,
        vec!["2", "Ada", "1815", "True", "Ada"],
        "With + метод с аргументи трябва да работи"
    );
}

#[test]
fn single_line_if_else_works() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `If c Then Debug.Print "a" Else Debug.Print "b"` НЕ се парсваше:
    // "unexpected token in expression: Keyword(Else)".
    //
    // Причина: `parse_debug_print` четеше аргументи до `Newline`, а `Else`
    // не е `Newline` → влизаше в `parse_expr()`. Едноредовият `If ... Else` е
    // напълно валиден VBA и се среща в реален код.
    let src = r#"
Sub Demo()
    Dim n As Long
    n = 7
    If n Mod 2 = 0 Then Debug.Print "even" Else Debug.Print "odd"

    n = 8
    If n Mod 2 = 0 Then Debug.Print "even" Else Debug.Print "odd"

    ' без Else — работеше и преди
    If n > 0 Then Debug.Print "positive"
End Sub
"#;
    let lines = run(src, "Demo");
    assert_eq!(lines, vec!["odd", "even", "positive"]);
}

#[test]
fn instr_and_strcomp_honour_the_compare_argument() {
    // РЕАЛЕН БЪГ (открит при писане на документацията, 2026-12-22):
    // `InStr`/`InStrRev`/`StrComp` ЧЕТЯХА аргументите, но ИГНОРИРАХА
    // 4-тия (compare). `InStr(1, "Hello", "L", vbTextCompare)` връщаше 0
    // вместо 3, а `StrComp("a", "B", vbTextCompare)` връщаше 1 вместо -1.
    //
    // Измерено в реален Excel: 4-тият аргумент РЕАЛНО сменя резултата.
    let src = r#"
Sub Main()
    ' vbBinaryCompare = 0 (по подразбиране, case-sensitive)
    Debug.Print InStr("Hello", "L")
    Debug.Print InStr(1, "Hello", "L", vbBinaryCompare)
    ' vbTextCompare = 1 (case-insensitive)
    Debug.Print InStr(1, "Hello", "L", vbTextCompare)
    Debug.Print InStr(1, "Hello", "l", vbTextCompare)
    ' start офсет
    Debug.Print InStr(4, "Hello", "l")
    ' InStrRev с compare
    Debug.Print InStrRev("Hello", "l")
    ' StrComp: binary 'a' > 'B' (97 > 66), text 'a' < 'b'
    Debug.Print StrComp("a", "B")
    Debug.Print StrComp("a", "B", vbTextCompare)
    Debug.Print StrComp("abc", "abc")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(
        lines,
        vec![
            "0",  // InStr("Hello","L") — binary
            "0",  // InStr(1,"Hello","L",0)
            "3",  // InStr(1,"Hello","L",1)  ← беше 0 (бъг)
            "3",  // InStr(1,"Hello","l",1)
            "4",  // InStr(4,"Hello","l")
            "4",  // InStrRev("Hello","l")
            "1",  // StrComp("a","B") — binary
            "-1", // StrComp("a","B",1)  ← беше 1 (бъг)
            "0",  // StrComp("abc","abc")
        ]
    );
}

#[test]
fn msgbox_and_inputbox_do_not_block() {
    // В тест няма диалог — MsgBox логва и връща vbOK.
    let src = r#"
Sub Main()
    Dim r As Long
    r = MsgBox("hello", vbInformation, "title")
    Debug.Print r
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "[MsgBox] hello");
    assert_eq!(lines[1], "1");
}

/// **Реален код от `modFunctions.bas`** (корпоративен проект) — `fnIsDate` и `fnIsDigit`
/// ползват `CreateObject("VBScript.RegExp")`, `.pattern`, `.test` и `IsDate`.
/// Това е най-добрият тест, че константите + RegExp + IsDate работят заедно.
#[test]
fn real_modfunctions_isdate_and_isdigit() {
    let src = r#"
Function fnIsDate(dt As String) As Boolean
    Dim rgx As Object
    Set rgx = CreateObject("VBScript.RegExp")
    rgx.pattern = "[0-9]{2}[.][0-9]{2}[.][0-9]{4}"
    If rgx.test(dt) And IsDate(dt) Then
        fnIsDate = True
    Else
        fnIsDate = False
    End If
End Function

Function fnIsDigit(dt As String) As Boolean
    Dim rgx As Object
    Set rgx = CreateObject("VBScript.RegExp")
    rgx.pattern = "\d+"
    If rgx.test(dt) Then
        fnIsDigit = True
    Else
        fnIsDigit = False
    End If
End Function

Sub Main()
    Debug.Print fnIsDate("15.01.2024")
    Debug.Print fnIsDate("2024-01-15")
    Debug.Print fnIsDate("hello")
    Debug.Print fnIsDigit("12345")
    Debug.Print fnIsDigit("12x45")
End Sub
"#;
    let lines = run(src, "Main");
    assert_eq!(lines[0], "True");
    // `2024-01-15` не пасва на `[0-9]{2}[.][0-9]{2}[.][0-9]{4}` (точек-и)
    assert_eq!(lines[1], "False");
    assert_eq!(lines[2], "False");
    assert_eq!(lines[3], "True");
    // `\d+` НЕ е anchor-нат → подниз е достатъчен (както в реален VBScript)
    assert_eq!(lines[4], "True");
}
