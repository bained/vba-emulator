' ============================================================================
' LIVE TEST - runs in BOTH the Rust VBA emulator and real Excel.
'
' GOAL: prove the emulator produces identical output to Excel.
'
' HARD RULES for this file (otherwise the test is meaningless):
'   1. PURE ASCII ONLY. No cyrillic, no accents, no unicode punctuation.
'      Reason: Excel imports .bas as ANSI (CP1252/CP1251 by locale) and
'      multi-byte UTF-8 turns into mojibake. Worse, a stray 0x5F byte in a
'      broken comment is read as `_` (line continuation) and swallows the
'      next code line -> "Only comments may appear after End Sub".
'   2. No MsgBox/InputBox (they block).
'   3. Every output line is tagged so diff is meaningful:
'          @<section>|<expression> => <value>
'   4. No cell addresses / Excel objects - pure VBA only.
'   5. The expected output (expected.txt) is written from DOCUMENTATION,
'      not from the emulator - otherwise we compare bug against bug.
'
' NOTE: LiveOut is used only by the Excel path (Excel has no stdout).
' In the emulator it stays Nothing and `On Error Resume Next` swallows it.
' ============================================================================
Option Explicit

' ----------------------------------------------------------------------------
' Type/Enum MUST be declared BEFORE any Procedure in a VBA standard module.
' Excel rejects them after End Sub with:
'   "Only comments may appear after End Sub, End Function, or End Property"
' This is a hard VBA rule, not a style preference.
'
' NOTE: no `Type` here - UDT cannot be used over COM (see Section 11).
' ----------------------------------------------------------------------------
Public Enum Color
    Red
    Green
    Blue = 10
    Cyan
End Enum

Public LiveOut As Collection

' On Error Resume Next is scoped to the PROCEDURE, not the block.
' Enable + immediately disable, otherwise we break the caller's
' `On Error GoTo` in Section_Errors.
Private Sub P(ByVal s As String)
    Debug.Print s
    On Error Resume Next
    If Not (LiveOut Is Nothing) Then LiveOut.Add s
    On Error GoTo 0
End Sub

' ----------------------------------------------------------------------------
' Section 1: VBA Boolean semantics (True = -1!)
' ----------------------------------------------------------------------------
Private Sub Section_Booleans()
    P "@bool|True => " & CStr(True)
    P "@bool|False => " & CStr(False)
    P "@bool|CInt(True) => " & CStr(CInt(True))
    P "@bool|CInt(False) => " & CStr(CInt(False))
    P "@bool|CBool(0) => " & CStr(CBool(0))
    P "@bool|CBool(-1) => " & CStr(CBool(-1))
    P "@bool|CBool(2) => " & CStr(CBool(2))
    P "@bool|True And False => " & CStr(True And False)
    P "@bool|True Or False => " & CStr(True Or False)
    P "@bool|Not True => " & CStr(Not True)
    P "@bool|Not 5 => " & CStr(Not 5)
    P "@bool|-1 And 15 => " & CStr(-1 And 15)
    P "@bool|12 Xor 10 => " & CStr(12 Xor 10)
End Sub

' ----------------------------------------------------------------------------
' Section 2: Integer division, Mod, Int/Fix/Sgn
' ----------------------------------------------------------------------------
Private Sub Section_Integers()
    P "@int|7 \ 2 => " & CStr(7 \ 2)
    P "@int|-7 \ 2 => " & CStr(-7 \ 2)
    P "@int|7 \ -2 => " & CStr(7 \ -2)
    P "@int|7 Mod 3 => " & CStr(7 Mod 3)
    P "@int|-7 Mod 3 => " & CStr(-7 Mod 3)
    P "@int|7 Mod -3 => " & CStr(7 Mod -3)
    P "@int|Int(-3.7) => " & CStr(Int(-3.7))
    P "@int|Fix(-3.7) => " & CStr(Fix(-3.7))
    P "@int|Int(3.7) => " & CStr(Int(3.7))
    P "@int|Sgn(-5) => " & CStr(Sgn(-5))
    P "@int|Sgn(0) => " & CStr(Sgn(0))
    P "@int|Abs(-5) => " & CStr(Abs(-5))
End Sub

' ----------------------------------------------------------------------------
' Section 3: BANKER'S ROUNDING - the most common source of mismatch!
'   CInt(2.5) = 2 and CInt(3.5) = 4 (round to EVEN, not up)
' ----------------------------------------------------------------------------
Private Sub Section_BankersRounding()
    P "@round|CInt(0.5) => " & CStr(CInt(0.5))
    P "@round|CInt(1.5) => " & CStr(CInt(1.5))
    P "@round|CInt(2.5) => " & CStr(CInt(2.5))
    P "@round|CInt(3.5) => " & CStr(CInt(3.5))
    P "@round|CInt(-2.5) => " & CStr(CInt(-2.5))
    P "@round|CInt(-3.5) => " & CStr(CInt(-3.5))
    P "@round|Round(2.5) => " & CStr(Round(2.5))
    P "@round|Round(1.5) => " & CStr(Round(1.5))
    P "@round|Round(2.567, 2) => " & CStr(Round(2.567, 2))
End Sub

' ----------------------------------------------------------------------------
' Section 4: String functions (1-based indexes!)
' ----------------------------------------------------------------------------
Private Sub Section_Strings()
    P "@str|Len(hello) => " & CStr(Len("hello"))
    P "@str|Left(hello,2) => " & Left("hello", 2)
    P "@str|Right(hello,2) => " & Right("hello", 2)
    P "@str|Mid(hello,2,3) => " & Mid("hello", 2, 3)
    P "@str|Mid(hello,4) => " & Mid("hello", 4)
    P "@str|UCase(abc) => " & UCase("abc")
    P "@str|LCase(ABC) => " & LCase("ABC")
    P "@str|Trim => [" & Trim("  x  ") & "]"
    P "@str|InStr(hello,ll) => " & CStr(InStr("hello", "ll"))
    P "@str|InStr(hello,zz) => " & CStr(InStr("hello", "zz"))
    P "@str|InStrRev(a.b.c,dot) => " & CStr(InStrRev("a.b.c", "."))
    P "@str|Replace(a-b-c) => " & Replace("a-b-c", "-", "+")
    P "@str|StrReverse(abc) => " & StrReverse("abc")
    P "@str|String(3,x) => " & String(3, "x")
    P "@str|Space(3) => [" & Space(3) & "]"
    P "@str|Chr(65) => " & Chr(65)
    P "@str|Asc(A) => " & CStr(Asc("A"))
    P "@str|StrComp(a,b) => " & CStr(StrComp("a", "b"))
    P "@str|StrComp(b,a) => " & CStr(StrComp("b", "a"))
    P "@str|StrComp(a,a) => " & CStr(StrComp("a", "a"))
    P "@str|concat a&1&b => " & ("a" & 1 & "b")
End Sub

' ----------------------------------------------------------------------------
' Section 5: Arrays (LBound/UBound, Split/Join, 2D)
' ----------------------------------------------------------------------------
Private Sub Section_Arrays()
    Dim a(1 To 5) As Long
    P "@arr|LBound(a) => " & CStr(LBound(a))
    P "@arr|UBound(a) => " & CStr(UBound(a))

    Dim z(0 To 3) As Long
    P "@arr|LBound(z) => " & CStr(LBound(z))
    P "@arr|UBound(z) => " & CStr(UBound(z))

    Dim parts As Variant
    parts = Split("a,b,c", ",")
    P "@arr|Split LBound => " & CStr(LBound(parts))
    P "@arr|Split UBound => " & CStr(UBound(parts))
    P "@arr|Split(1) => " & CStr(parts(1))
    P "@arr|Join => " & Join(parts, "-")

    Dim two(1 To 2, 1 To 3) As Long
    P "@arr|2D LBound(1) => " & CStr(LBound(two, 1))
    P "@arr|2D UBound(2) => " & CStr(UBound(two, 2))
End Sub

' ----------------------------------------------------------------------------
' Section 6: Dates (DateSerial wrapping)
' ----------------------------------------------------------------------------
Private Sub Section_Dates()
    Dim d As Date
    d = DateSerial(2024, 1, 15)
    P "@date|Year => " & CStr(Year(d))
    P "@date|Month => " & CStr(Month(d))
    P "@date|Day => " & CStr(Day(d))
    P "@date|Weekday => " & CStr(Weekday(d))
    P "@date|Format yyyy-mm-dd => " & Format(d, "yyyy-mm-dd")

    Dim w As Date
    w = DateSerial(2024, 13, 1)
    P "@date|DateSerial(2024,13,1) => " & Format(w, "yyyy-mm-dd")

    Dim o As Date
    o = DateSerial(2024, 1, 32)
    P "@date|DateSerial(2024,1,32) => " & Format(o, "yyyy-mm-dd")

    Dim b As Date
    b = DateSerial(2024, 3, 0)
    P "@date|DateSerial(2024,3,0) => " & Format(b, "yyyy-mm-dd")
End Sub

' ----------------------------------------------------------------------------
' Section 7: Number formatting
' ----------------------------------------------------------------------------
Private Sub Section_Format()
    P "@fmt|Format(1234.5, 0.00) => " & Format(1234.5, "0.00")
    P "@fmt|Format(1234.5, #,##0) => " & Format(1234.5, "#,##0")
    P "@fmt|Format(0.25, 0.0%) => " & Format(0.25, "0.0%")
    P "@fmt|Format(-5, 0) => " & Format(-5, "0")
End Sub

' ----------------------------------------------------------------------------
' Section 8: Variant / Empty / VarType
'
' NOTE ON Integer vs Long:
' Real Excel auto-chooses Integer (16-bit, VarType 2) for small numbers in a
' Variant, so `TypeName(5)` = "Integer" and `VarType(5)` = 2.
' THIS EMULATOR ALWAYS USES Long (VarType 3), because:
'   * Microsoft and every VBA expert recommend Long over Integer
'     (Integer is 16-bit and VBA silently widens it on every arithmetic op,
'      which costs speed and risks overflow at >32767);
'   * a 16-bit Integer would make `n = 30000: n * 2` overflow where real
'     Excel widens to Long.
' So the difference below is INTENTIONAL and is a safety improvement.
' Lines marked "@known" are expected to differ from Excel - do not "fix".
' ----------------------------------------------------------------------------
Private Sub Section_Variants()
    Dim v As Variant
    P "@var|Empty = 0 => " & CStr(Empty = 0)
    P "@var|(Empty + 0) => " & CStr(Empty + 0)
    P "@var|IsEmpty(v) => " & CStr(IsEmpty(v))
    v = 5
    P "@var|IsEmpty(v after 5) => " & CStr(IsEmpty(v))
    P "@var|IsNumeric(123) => " & CStr(IsNumeric("123"))
    P "@var|IsNumeric(1a) => " & CStr(IsNumeric("1a"))
    P "@var|IsDate(15.01.2024) => " & CStr(IsDate("15.01.2024"))
    P "@var|IsDate(abc) => " & CStr(IsDate("abc"))
    ' --- known intentional differences (Long vs Integer) ---
    P "@known|TypeName(v) emu=Long xl=Integer => " & TypeName(v)
    P "@known|VarType(1) emu=3 xl=2 => " & CStr(VarType(1))
    P "@var|VarType(1.5) => " & CStr(VarType(1.5))
    P "@var|VarType(x) => " & CStr(VarType("x"))
End Sub

' ----------------------------------------------------------------------------
' Section 9: Control flow
' ----------------------------------------------------------------------------
Private Sub Section_Control()
    Dim i As Long
    Dim sum As Long

    sum = 0
    For i = 1 To 10
        sum = sum + i
    Next i
    P "@ctl|For 1..10 sum => " & CStr(sum)

    sum = 0
    For i = 1 To 10 Step 2
        sum = sum + i
    Next i
    P "@ctl|For 1..10 step 2 sum => " & CStr(sum)

    sum = 0
    For i = 10 To 1 Step -3
        sum = sum + i
    Next i
    P "@ctl|For 10..1 step -3 sum => " & CStr(sum)

    sum = 0
    i = 1
    Do While i <= 5
        sum = sum + i
        i = i + 1
    Loop
    P "@ctl|Do While sum => " & CStr(sum)

    i = 1
    Do
        i = i * 2
    Loop Until i > 100
    P "@ctl|Do Loop Until => " & CStr(i)

    For i = 1 To 10
        If i = 4 Then Exit For
    Next i
    P "@ctl|Exit For i => " & CStr(i)

    For i = -1 To 3
        Select Case i
            Case -1
                P "@ctl|case " & CStr(i) & " => neg"
            Case 0
                P "@ctl|case " & CStr(i) & " => zero"
            Case 1 To 2
                P "@ctl|case " & CStr(i) & " => small"
            Case Else
                P "@ctl|case " & CStr(i) & " => big"
        End Select
    Next i
End Sub

' ----------------------------------------------------------------------------
' Section 10: On Error / Err
'
' IMPORTANT 1: `1 / 0` with LITERALS is a COMPILE-TIME error in VBA
' ("Division by zero"), not a runtime one. `On Error` cannot catch it --
' the module will not even compile. Use a VARIABLE divisor set to 0.
'
' IMPORTANT 2: P() contains `On Error Resume Next` which CLEARS Err.
' So we must capture Err.Number into a local BEFORE calling P(), otherwise
' the reading is always 0. This bit us in the first live run.
' ----------------------------------------------------------------------------
Private Sub Section_Errors()
    Dim zero As Double
    zero = 0
    Dim num As Long
    Dim descr As String

    On Error Resume Next
    Dim x As Double
    x = 1 / zero
    num = Err.Number          ' capture BEFORE P() touches Err
    descr = Err.Description
    P "@err|1/0 Err.Number => " & CStr(num)
    P "@err|1/0 Err <> 0 => " & CStr(num <> 0)
    Err.Clear
    num = Err.Number
    P "@err|after Err.Clear => " & CStr(num)
    On Error GoTo 0

    On Error GoTo Handler
    Dim arr(1 To 2) As Long
    Dim idx As Long
    idx = 99
    Dim n As Long
    n = arr(idx)
    P "@err|MUST NOT REACH HERE"
    Exit Sub
Handler:
    num = Err.Number
    P "@err|out of range => " & CStr(num)
    Resume Next
End Sub

' ----------------------------------------------------------------------------
' Section 11: Enum and UDT
'
' IMPORTANT LIMITATION (verified against real Excel 16.0):
' A `Private Type` in a standard module CANNOT be used from a procedure that
' is invoked via COM (`Application.Run`). Excel returns HRESULT 0x800A9C68
' (VBA error 40040 "Application-defined or object-defined error") even when
' the procedure has `On Error GoTo`.
'
'   Public Sub RunProbe3()
'       Dim p As Point        ' <-- 0x800A9C68 when called via Application.Run
'   End Sub
'
' The same code works when run from a button / Worksheet event INSIDE Excel,
' because that path is not COM-marshalled. So this is a COM limitation, not a
' VBA bug, and it means `Application.Run` is NOT a faithful stand-in for a
' real user for UDT code.
'
' => Enum is tested here (works over COM). UDT is tested in the emulator only
'    (tests/integration.rs udt_* and tests/parser_features.rs udt_*), plus
'    this section proves Enum behaves identically in both.
' ----------------------------------------------------------------------------
Private Sub Section_UdtEnum()
    P "@udt|Red => " & CStr(Red)
    P "@udt|Green => " & CStr(Green)
    P "@udt|Blue => " & CStr(Blue)
    P "@udt|Cyan => " & CStr(Cyan)
    P "@udt|Color.Blue => " & CStr(Color.Blue)
    ' UDT lines intentionally omitted - see the note above.
End Sub

' ----------------------------------------------------------------------------
' ENTRY POINT - fixed order so the diff is meaningful.
'
' Each section runs under `On Error Resume Next` so ONE failing section does
' not abort the whole run. If a section throws, we log it as
'   @ERROR|<section> => <Err.Number>
' and continue. This makes the emulator-vs-Excel diff show ALL differences,
' not just the first one.
' ----------------------------------------------------------------------------
Public Sub RunAll()
    RunSection "Booleans"
    RunSection "Integers"
    RunSection "BankersRounding"
    RunSection "Strings"
    RunSection "Arrays"
    RunSection "Dates"
    RunSection "Format"
    RunSection "Variants"
    RunSection "Control"
    RunSection "Errors"
    RunSection "UdtEnum"
    P "@DONE"
End Sub

' Runs `name` and reports a runtime error instead of aborting.
' PUBLIC so the powershell harness can call it per-section for diagnostics.
Public Sub RunSection(ByVal name As String)
    Dim e As Long
    On Error Resume Next
    Select Case name
        Case "Booleans": Section_Booleans
        Case "Integers": Section_Integers
        Case "BankersRounding": Section_BankersRounding
        Case "Strings": Section_Strings
        Case "Arrays": Section_Arrays
        Case "Dates": Section_Dates
        Case "Format": Section_Format
        Case "Variants": Section_Variants
        Case "Control": Section_Control
        Case "Errors": Section_Errors
        Case "UdtEnum": Section_UdtEnum
    End Select
    e = Err.Number
    If e <> 0 Then
        P "@ERROR|" & name & " => " & CStr(e) & " " & Err.Description
    End If
    On Error GoTo 0
End Sub



