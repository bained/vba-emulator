Option Explicit

' Probe #9: Input # с МНОГОРЕДОВИ записи.
'
' Целта е да разберем точната семантика, преди да пишем код:
'   * прескача ли Input # редовете, когато иска повече стойности?
'   * какво дава в края на файла?
'   * как се държи с Print # (без кавички) vs Write # (с кавички)?
'   * как типизира стойностите?
'   * какво прави с водещи/следващи интервали?

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim a As String
    Dim b As String
    Dim c As String
    Dim d As String
    Dim i As Long
    Dim dv As Double
    Dim bv As Boolean

    Buf = ""
    p = Environ("TEMP") & "\vba_input.txt"

    ' ================================================================
    ' Т1: 2 реда, Write # (с кавички), Input # иска 2 стойности
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Write #f, "a1"; "b1"
    Write #f, "a2"; "b2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b
    Buf = Buf & "@T1|a=" & a & "|b=" & b & "|eof=" & CStr(EOF(f)) & vbLf
    Input #f, a, b
    Buf = Buf & "@T1|a=" & a & "|b=" & b & "|eof=" & CStr(EOF(f)) & vbLf
    Close #f

    ' ================================================================
    ' Т2: КЛЮЧОВО — 2 реда, Input # иска ТРИ стойности
    '     Прескача ли реда? (това е многоредовият запис)
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Write #f, "a1"; "b1"
    Write #f, "a2"; "b2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c
    Buf = Buf & "@T2|a=" & a & "|b=" & b & "|c=" & c & vbLf
    Close #f

    ' ================================================================
    ' Т3: ЧЕТИРИ стойности от 2 реда
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Write #f, "a1"; "b1"
    Write #f, "a2"; "b2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c, d
    Buf = Buf & "@T3|a=" & a & "|b=" & b & "|c=" & c & "|d=" & d & vbLf
    Close #f

    ' ================================================================
    ' Т4: Print # (БЕЗ кавички) — как се типизира?
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Print #f, "42,3.5,hello"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c
    Buf = Buf & "@T4|a=" & a & "|b=" & b & "|c=" & c & vbLf
    Close #f

    ' ================================================================
    ' Т5: Print # с няколко аргумента и ;
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Print #f, "x1"; ","; "y1"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b
    Buf = Buf & "@T5|a=" & a & "|b=" & b & vbLf
    Close #f

    ' ================================================================
    ' Т6: В КРАЯ на файла — какво дава?
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Write #f, "only"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a
    Buf = Buf & "@T6|a=" & a & "|eof=" & CStr(EOF(f)) & vbLf
    On Error Resume Next
    Err.Clear
    Input #f, b
    Buf = Buf & "@T6|past_eof|err=" & CStr(Err.Number) & "|b=" & b & vbLf
    Err.Clear
    Close #f
    On Error GoTo 0

    ' ================================================================
    ' Т7: Числа и boolean — типизация от Write #
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Write #f, 42; 3.14; True
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, i, dv, bv
    Buf = Buf & "@T7|i=" & CStr(i) & "|dv=" & CStr(dv) & "|bv=" & CStr(bv) & vbLf
    Close #f

    ' ================================================================
    ' Т8: Празни полета (последователни запетаи)
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Print #f, "a,,c"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c
    Buf = Buf & "@T8|a=" & a & "|b=" & b & "|c=" & c & "|lenb=" & CStr(Len(b)) & vbLf
    Close #f

    ' ================================================================
    ' Т9: Интервали около стойностите
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Print #f, "  padded  , x "
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b
    Buf = Buf & "@T9|a=[" & a & "]|b=[" & b & "]" & vbLf
    Close #f

    ' ================================================================
    ' Т10: Кавички вътре в низа (Write # удвоява)
    ' ================================================================
    f = FreeFile
    Open p For Output As #f
    Write #f, "he said ""hi"""; "ok"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b
    Buf = Buf & "@T10|a=[" & a & "]|b=[" & b & "]" & vbLf
    Close #f

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
