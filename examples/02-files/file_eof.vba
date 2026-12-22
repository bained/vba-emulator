Option Explicit

' Probe #10 (for the emulator): EOF semantics.
' Same code as tests/excel_live/ProbeEof.bas, but with Debug.Print.

Sub Main()
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim a As String
    Dim b As String
    Dim n As Long

    p = "vba_eof.txt"

    f = FreeFile
    Open p For Output As #f
    Print #f, "only"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Debug.Print "@T1|before=" & CStr(EOF(f))
    Line Input #f, s
    Debug.Print "@T1|after_line_input|eof=" & CStr(EOF(f))
    Close #f

    f = FreeFile
    Open p For Output As #f
    Write #f, "only"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a
    Debug.Print "@T2|after_input|eof=" & CStr(EOF(f))
    Close #f

    f = FreeFile
    Open p For Output As #f
    Print #f, "line1";
    Print #f, ""
    Print #f, "line3"
    Close #f
    f = FreeFile
    Open p For Input As #f
    n = 0
    Do While Not EOF(f)
        Line Input #f, s
        n = n + 1
        Debug.Print "@T3|" & CStr(n) & "=[" & s & "]"
    Loop
    Debug.Print "@T3|count=" & CStr(n)
    Close #f

    f = FreeFile
    Open p For Output As #f
    Close #f
    f = FreeFile
    Open p For Input As #f
    Debug.Print "@T4|empty_file_eof=" & CStr(EOF(f))
    Close #f

    f = FreeFile
    Open p For Output As #f
    Write #f, "r1"
    Write #f, "r2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a
    Debug.Print "@T5|after_first|eof=" & CStr(EOF(f)) & "|a=" & a
    Input #f, b
    Debug.Print "@T5|after_second|eof=" & CStr(EOF(f)) & "|b=" & b
    Close #f

    f = FreeFile
    Open p For Output As #f
    Print #f, "a"
    Print #f, ""
    Print #f, "b"
    Close #f
    f = FreeFile
    Open p For Input As #f
    n = 0
    Do While Not EOF(f)
        Line Input #f, s
        n = n + 1
        If n <= 5 Then
            Debug.Print "@T6|" & CStr(n) & "=[" & s & "]"
        End If
    Loop
    Debug.Print "@T6|count=" & CStr(n)
    Close #f

    Debug.Print "@DONE"
End Sub
