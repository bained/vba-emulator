Option Explicit

' Probe #7: само "Print #f" без аргументи (нов ред).

Public Function RunProbe() As String
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim r As String
    Dim cnt As Long

    p = Environ("TEMP") & "\vba_p7.txt"
    r = ""

    f = FreeFile
    Open p For Output As #f
    Print #f, "X"
    Print #f
    Print #f, "Y"
    Close #f

    cnt = 0
    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        cnt = cnt + 1
        r = r & "@L" & CStr(cnt) & "|" & s & "|len=" & CStr(Len(s)) & vbLf
    Loop
    Close #f

    r = r & "@cnt|" & CStr(cnt) & vbLf
    r = r & "@DONE" & vbLf
    RunProbe = r
End Function
