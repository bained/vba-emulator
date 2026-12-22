' ---------------------------------------------------------------------------
' how_real_code_is_written.vba — constructs seen in PRODUCTION VBA code
' (a 47-module / 14 421-line project), which older versions of the emulator
' could not parse.
'
' Shows:
'   * write by key:   `Set d("k") = obj` and `d("k") = v` (Dictionary)
'   * `Like` with wildcards (Option Compare Binary = case-sensitive)
'   * hex literals `&H` and a type suffix `100#`
'   * contextual keywords used as names (`version`, `step`)
'   * a bare name on its own line = a call, for `Sub` only
'
' Run:  vba-emulator examples/01-basics/how_real_code_is_written.vba Main
' ---------------------------------------------------------------------------
Option Explicit

' Colours as in a real modConfig.bas - `&H` is hex, NOT concatenation.
Private Const COLOR_OK As Long = &HD8F0D8
Private Const COLOR_ERROR As Long = &HCEC7FF
' `#` after a number = Double (as in real code: `... / 100#`)
Private Const MONEY_SCALE As Double = 100#

' Helper Sub that writes a result into a Dictionary by key.
Private Sub SetStatus(ByRef result As Object, ByVal isError As Boolean)
    If isError Then
        Set result("color") = COLOR_ERROR
        result("message") = "error"
    Else
        Set result("color") = COLOR_OK
        result("message") = "ok"
    End If
End Sub

' `version` is a keyword everywhere else, but here it is an ordinary variable.
Public Function SchemaProblem(ByVal version As Long) As String
    Dim step As Long
    step = 0
    SchemaProblem = ""
    If version > 3 Then
        SchemaProblem = "file is newer than this build"
        Exit Function
    End If
    For step = version To 3
        ' migrations...
    Next step
End Function

' `Like` - the same form SqlQuery.cls uses for SQL validation.
Public Function LooksLikeSql(ByVal sql As String) As Boolean
    LooksLikeSql = False
    If sql Like "SELECT *" Then LooksLikeSql = True
    If sql Like "*FROM *" Then LooksLikeSql = True
End Function

Private Sub DemoMoney()
    Dim cents As Double
    Dim fractionText As String
    fractionText = "07"
    cents = 0
    ' `100#` (Double suffix) - exactly as in real code
    If Len(fractionText) = 2 Then cents = CDbl(CLng(fractionText)) / 100#
    Debug.Print "@money=" & CStr(cents)
End Sub

Sub Main()
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")

    SetStatus result, False
    Debug.Print "@ok.color=" & CStr(result("color"))
    Debug.Print "@ok.message=" & CStr(result("message"))
    Debug.Print "@hex.ok=" & CStr(COLOR_OK)
    Debug.Print "@hex.err=" & CStr(COLOR_ERROR)
    Debug.Print "@scale=" & CStr(MONEY_SCALE)

    SetStatus result, True
    Debug.Print "@err.message=" & CStr(result("message"))
    Debug.Print "@err.color=" & CStr(result("color"))

    Debug.Print "@schema=" & SchemaProblem(5)
    Debug.Print "@schema=" & SchemaProblem(1)

    Debug.Print "@sql1=" & CStr(LooksLikeSql("SELECT a FROM t"))
    Debug.Print "@sql2=" & CStr(LooksLikeSql("select a from t"))
    Debug.Print "@sql3=" & CStr(LooksLikeSql("DELETE FROM t"))

    DemoMoney
End Sub
