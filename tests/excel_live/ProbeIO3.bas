Option Explicit

' Probe #3: САМО Print # с разделители, без никакви функции.
' Връща не hex, а прочетеното с Line Input — по-просто.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim s As String

    Buf = ""
    p = Environ("TEMP") & "\vba_sep3.txt"

    f = FreeFile
    Open p For Output As #f
    Print #f, "A"; "B"
    Print #f, "C", "D"
    Print #f, "E"
    Print #f
    Close #f

    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        Buf = Buf & "@L|" & s & "|len=" & CStr(Len(s)) & vbLf
    Loop
    Close #f

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
