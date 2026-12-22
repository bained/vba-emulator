Option Explicit

' ProbeFileIO.bas — САМО доказано компилируеми конструкции.
'
' НАУЧЕНО ОТ РЕАЛЕН EXCEL (2026-12-21):
'   * `Print #f, a, b`  (запетая между аргументите) = COMPILE ERROR
'   * `Print #f`        (без аргументи)              = COMPILE ERROR
'   * `Print #f, a; b`  (точка и запетая)            = OK, залепва "ab"
' Затова по-долу НЯМА запетая между аргументите и НЯМА Print без аргументи.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim n As Long

    Buf = ""
    p = Environ("TEMP") & "\vba_fileio.txt"

    ' --- 1. FreeFile ---
    f = FreeFile
    Buf = Buf & "@free|first|" & CStr(f) & vbLf

    ' --- 2. Print # с ; (без разделител) ---
    Open p For Output As #f
    Print #f, "A"; "B"
    Print #f, "single"
    Close #f
    Buf = Buf & "@free|afterclose|" & CStr(FreeFile()) & vbLf

    ' --- 3. Четем редовете ---
    f = FreeFile
    Open p For Input As #f
    n = 0
    Do While Not EOF(f)
        Line Input #f, s
        n = n + 1
        Buf = Buf & "@line|" & CStr(n) & "|" & s & "|len=" & CStr(Len(s)) & vbLf
    Loop
    Buf = Buf & "@eof|" & CStr(EOF(f)) & vbLf
    Buf = Buf & "@lof|gt0|" & CStr(LOF(f) > 0) & vbLf
    Close #f

    ' --- 4. Write # с ; ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "W1"; "W2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    Buf = Buf & "@write|" & s & vbLf

    ' --- 5. Write # числа и bool ---
    f = FreeFile
    Open p For Output As #f
    Write #f, 42
    Write #f, True
    Close #f
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Buf = Buf & "@wint|" & s & vbLf
    Line Input #f, s
    Buf = Buf & "@wbool|" & s & vbLf
    Close #f

    ' --- 6. Print # с ; след последния (без нов ред) ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "P";
    Print #f, "Q"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    Buf = Buf & "@trail|" & s & vbLf

    ' --- 7. Append ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "base"
    Close #f
    f = FreeFile
    Open p For Append As #f
    Print #f, "appended"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        Buf = Buf & "@app|" & s & vbLf
    Loop
    Close #f

    ' --- 8. Open For Input на липсващ файл ---
    On Error Resume Next
    Err.Clear
    f = FreeFile
    Open Environ("TEMP") & "\vba_no_such_42.txt" For Input As #f
    Buf = Buf & "@miss|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    Close #f
    On Error GoTo 0

    ' --- 9. Close без номер ---
    f = FreeFile
    Open p For Output As #f
    Close
    Buf = Buf & "@closeall|ok" & vbLf

    ' --- 10. Dir / FileLen ---
    Buf = Buf & "@dir|" & Dir(p) & vbLf
    Buf = Buf & "@filelen|gt0|" & CStr(FileLen(p) > 0) & vbLf

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
