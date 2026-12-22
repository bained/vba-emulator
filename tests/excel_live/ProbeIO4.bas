Option Explicit

' Probe #4: ЕДИН Print # с точка и запетая.

Public Function RunProbe() As String
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim r As String

    p = Environ("TEMP") & "\vba_semi.txt"
    r = ""

    f = FreeFile
    Open p For Output As #f
    Print #f, "A"; "B"
    Close #f

    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f

    r = r & "@one|" & s & "|len=" & CStr(Len(s)) & vbLf
    r = r & "@DONE" & vbLf
    RunProbe = r
End Function
