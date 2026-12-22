Option Explicit

' ============================================================================
' Реален тест #2: останалите функции от modFunctions.bas.
'
' Всяка е в собствен Sub, за да виждаме ТОЧНО коя гърми (не спира всички).
' Main вика всяка през TSub, който хваща грешка и логва.
' ============================================================================

Sub Main()
    Debug.Print "@start"
    RunSafe "A_isdate", "fnIsDate"
    RunSafe "B_isint", "fnIsInt"
    RunSafe "C_col2letter", "fnColumnToLetter"
    RunSafe "D_decimal", "fnDecimalSeparator"
    RunSafe "E_monthnum", "fnMonthNumber"
    RunSafe "F_currentdate", "fnCurrentDate"
    RunSafe "G_lastday", "fnLastDay"
    RunSafe "H_1dTo2d", "fn1dTo2dArr"
    RunSafe "I_convDotComma", "fnConvertDotToComma"
    RunSafe "J_arrlen", "fnArrayLen"
    RunSafe "K_isoweek", "fnIsoWeek"
    Debug.Print "@DONE"
End Sub

' Вика Sub по име през Application.Run-подобен механизъм.
' За емулатора: просто Select Case (няма Application.Run).
Sub RunSafe(ByVal label As String, ByVal which As String)
    Debug.Print "@begin|" & label
    On Error Resume Next
    Select Case which
        Case "fnIsDate"
            Debug.Print "@ok|fnIsDate=" & CStr(fnIsDate("15.01.2024"))
        Case "fnIsInt"
            Debug.Print "@ok|fnIsInt(42)=" & CStr(fnIsInt(42))
        Case "fnColumnToLetter"
            Debug.Print "@ok|col(1)=" & fnColumnToLetter(1)
            Debug.Print "@ok|col(26)=" & fnColumnToLetter(26)
            Debug.Print "@ok|col(27)=" & fnColumnToLetter(27)
            Debug.Print "@ok|col(28)=" & fnColumnToLetter(28)
            Debug.Print "@ok|col(52)=" & fnColumnToLetter(52)
        Case "fnDecimalSeparator"
            Debug.Print "@ok|decimal=[" & DecimalSeparator() & "]"
        Case "fnMonthNumber"
            Debug.Print "@ok|Jan=" & CStr(fnMonthNumber("Jan"))
            Debug.Print "@ok|Dec=" & CStr(fnMonthNumber("Dec"))
        Case "fnCurrentDate"
            Debug.Print "@ok|current=[" & fnCurrentDate(#1/15/2024#) & "]"
        Case "fnLastDay"
            Debug.Print "@ok|lastday=[" & fnLastDay(#1/15/2024#) & "]"
        Case "fn1dTo2dArr"
            Dim a1 As Variant
            a1 = Array(10, 20, 30)
            Dim a2 As Variant
            a2 = fn1dTo2dArr(a1)
            Debug.Print "@ok|1dTo2d|is_arr=" & CStr(IsArray(a2))
        Case "fnConvertDotToComma"
            Dim m As Variant
            Dim r As Variant
            ReDim m(0 To 1, 0 To 0)
            m(0, 0) = "1.5"
            m(1, 0) = "2.75"
            r = convertDotToComma(m)
            Debug.Print "@ok|conv|r0=" & CStr(r(0, 0)) & "|r1=" & CStr(r(1, 0))
        Case "fnArrayLen"
            Dim q As Variant
            q = Array(1, 2, 3, 4)
            Debug.Print "@ok|arrlen=" & CStr(fnArrayLen(q))
        Case "fnIsoWeek"
            Debug.Print "@ok|iso=" & CStr(fnIsoWeekNumber(#1/15/2024#))
    End Select
    If Err.Number <> 0 Then
        Debug.Print "@fail|" & label & "|err=" & CStr(Err.Number) & "|" & Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    Debug.Print "@end|" & label
End Sub
