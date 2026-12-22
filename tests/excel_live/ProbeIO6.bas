Option Explicit

' Probe #6: Print # без аргументи + Write # (кавички, bool, число).

Public Function RunProbe() As String
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim r As String

    p = Environ("TEMP") & "\vba_p6.txt"
    r = ""

    ' --- Print # без аргументи ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "X"
    Print #f
    Print #f, "Y"
    Close #f

    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        r = r & "@noarg|" & s & "|len=" & CStr(Len(s)) & vbLf
    Loop
    Close #f

    ' --- Write # низ ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "A"; "B"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    r = r & "@w_str|" & s & vbLf

    ' --- Write # число и bool ---
    f = FreeFile
    Open p For Output As #f
    Write #f, 42
    Write #f, True
    Write #f, False
    Write #f, 3.14
    Close #f
    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        r = r & "@w_val|" & s & vbLf
    Loop
    Close #f

    ' --- Write # низ с кавичка ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "he said ""hi"""
    Close #f
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    r = r & "@w_quote|" & s & vbLf

    ' --- Print # с ; после последния (без нов ред) ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "P";
    Print #f, "Q"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    r = r & "@trail|" & s & vbLf

    r = r & "@DONE" & vbLf
    RunProbe = r
End Function
