Option Explicit

' Probe #11 (for the emulator): Kill semantics.
' Same code as tests/excel_live/ProbeKill.bas, but with Debug.Print.

Sub Main()
    Dim p As String
    Dim f As Integer

    p = Environ("TEMP") & "\vba_kill.txt"

    Debug.Print "@a|start|path=" & p

    f = FreeFile
    Open p For Output As #f
    Print #f, "to be killed"
    Close #f
    Debug.Print "@b|created|dir=" & Dir(p)

    Debug.Print "@c|before_kill"
    On Error Resume Next
    Err.Clear
    Kill p
    Debug.Print "@d|after_kill|err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0

    Debug.Print "@e|dir_after=[" & Dir(p) & "]"

    On Error Resume Next
    Err.Clear
    Kill Environ("TEMP") & "\vba_no_such_kill.txt"
    Debug.Print "@f|kill_missing|err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0

    f = FreeFile
    Open p For Output As #f
    Print #f, "locked"
    Debug.Print "@g|reopened"
    On Error Resume Next
    Err.Clear
    Kill p
    Debug.Print "@h|kill_open_file|err=" & CStr(Err.Number)
    Err.Clear
    Close #f
    On Error GoTo 0
    Debug.Print "@i|closed"

    On Error Resume Next
    Err.Clear
    Kill p
    Debug.Print "@j|kill_after_close|err=" & CStr(Err.Number)
    Err.Clear
    On Error GoTo 0

    Debug.Print "@k|dir_final=[" & Dir(p) & "]"
    Debug.Print "@DONE"
End Sub
