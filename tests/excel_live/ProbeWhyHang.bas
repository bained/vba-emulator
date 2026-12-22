Option Explicit

' Probe #12: КАКВО точно висеше в ProbeFileLen?
'
' Разликите между ProbeKill (работи) и ProbeFileLen (виси):
'   * FileLen СЛЕД Kill
'   * Close БЕЗ номер (затваря всички)
'   * FileLen на несъществуващ файл
'
' Всяка стъпка Sofia записва, за да видим къде спира.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer

    Buf = ""
    p = Environ("TEMP") & "\vba_fl2.txt"

    ' --- Т1: FileLen на НЕСЪЩЕСТВУВАЩ файл ---
    Buf = Buf & "@t1|before" & vbLf
    On Error Resume Next
    Err.Clear
    Buf = Buf & "@t1|missing_flen|" & CStr(FileLen(Environ("TEMP") & "\no_fl2.txt")) & "|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    On Error GoTo 0

    ' --- Т2: Close БЕЗ номер (нищо отворено) ---
    Buf = Buf & "@t2|before_close_all" & vbLf
    Close
    Buf = Buf & "@t2|after_close_all" & vbLf

    ' --- Т3: FileLen след Kill ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "abc"
    Close #f
    Buf = Buf & "@t3|created|flen=" & CStr(FileLen(p)) & vbLf
    Kill p
    Buf = Buf & "@t3|killed" & vbLf
    On Error Resume Next
    Err.Clear
    Buf = Buf & "@t3|flen_after_kill|" & CStr(FileLen(p)) & "|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    On Error GoTo 0

    ' --- Т4: Close БЕЗ номер след Open For Output ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "x"
    Buf = Buf & "@t4|opened" & vbLf
    Close
    Buf = Buf & "@t4|closed_all|flen=" & CStr(FileLen(p)) & vbLf

    ' --- Т5: Dir на несъществуващ ---
    Buf = Buf & "@t5|dir_missing=[" & Dir(Environ("TEMP") & "\no_dir_fl2.txt") & "]" & vbLf

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
