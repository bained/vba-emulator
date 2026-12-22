Option Explicit

' Probe #5: Print # с comma + Print # без аргументи (едно по едно).

Public Function RunProbe() As String
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim r As String

    p = Environ("TEMP") & "\vba_comma5.txt"
    r = ""

    ' --- A: само comma между аргументите ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "A", "B"
    Close #f

    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    r = r & "@comma|" & s & "|len=" & CStr(Len(s)) & vbLf

    ' --- B: Print # без аргументи ---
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

    r = r & "@DONE" & vbLf
    RunProbe = r
End Function
