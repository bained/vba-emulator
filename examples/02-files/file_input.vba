Option Explicit

' Probe #9 (for the emulator): Input # with multi-line records.
' Same code as tests/excel_live/ProbeInput.bas, but with Debug.Print
' so the output can be diffed directly against excel_input.txt.

Sub Main()
    Dim p As String
    Dim f As Integer
    Dim a As String
    Dim b As String
    Dim c As String
    Dim d As String

    p = "vba_input.txt"

    ' T2: 2 lines, asks for 3 values -> skips to the next line
    f = FreeFile
    Open p For Output As #f
    Write #f, "a1"; "b1"
    Write #f, "a2"; "b2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c
    Debug.Print "@T2|a=" & a & "|b=" & b & "|c=" & c
    Close #f

    ' T3: 4 values from 2 lines
    f = FreeFile
    Open p For Output As #f
    Write #f, "a1"; "b1"
    Write #f, "a2"; "b2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c, d
    Debug.Print "@T3|a=" & a & "|b=" & b & "|c=" & c & "|d=" & d
    Close #f

    ' T4: Print # without quotes -> typing
    f = FreeFile
    Open p For Output As #f
    Print #f, "42,3.5,hello"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c
    Debug.Print "@T4|a=" & a & "|b=" & b & "|c=" & c
    Close #f

    ' T8: empty field
    f = FreeFile
    Open p For Output As #f
    Print #f, "a,,c"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b, c
    Debug.Print "@T8|a=" & a & "|b=" & b & "|c=" & c & "|lenb=" & CStr(Len(b))
    Close #f

    ' T9: whitespace
    f = FreeFile
    Open p For Output As #f
    Print #f, "  padded  , x "
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b
    Debug.Print "@T9|a=[" & a & "]|b=[" & b & "]"
    Close #f

    ' T10: doubled quotes
    f = FreeFile
    Open p For Output As #f
    Write #f, "he said ""hi"""; "ok"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a, b
    Debug.Print "@T10|a=[" & a & "]|b=[" & b & "]"
    Close #f

    ' T6: read past the end -> Err 62
    f = FreeFile
    Open p For Output As #f
    Write #f, "only"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a
    Debug.Print "@T6|a=" & a & "|eof=" & CStr(EOF(f))
    On Error Resume Next
    Err.Clear
    Input #f, b
    Debug.Print "@T6|past_eof|err=" & CStr(Err.Number)
    Err.Clear
    Close #f
    On Error GoTo 0

    Debug.Print "@DONE"
End Sub
