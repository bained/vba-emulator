Option Explicit

' Минимален probe #1: само Open For Output / Print / Close / Open For Input.
' Без Get/Put/Seek/Binary. Без висящи разделители.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim s As String

    Buf = ""
    p = Environ("TEMP") & "\vba_io_min.txt"

    f = FreeFile
    Buf = Buf & "@free|" & CStr(f) & vbLf

    Open p For Output As #f
    Print #f, "one"
    Print #f, "two"
    Close #f

    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        Buf = Buf & "@read|" & s & vbLf
    Loop
    Close #f

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
