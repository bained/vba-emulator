Option Explicit

' Probe #11: Kill — защо висеше в ProbeFileLen?
'
' Хипотези:
'   1. Kill върху файл, който е ОТВОРЕН (#f не е затворен) → ?
'   2. Kill несъществуващ → Err 53 (очаквано)
'   3. Kill на файл в %TEMP% → блокиран от антивирусна/Excel?
'   4. Dir след Kill → ?
'
' Стъпка по стъпка, всяка стъпка записва в Buf ПРЕДИ да продължи,
' за да видим къде спира при висене.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer

    Buf = ""
    p = Environ("TEMP") & "\vba_kill.txt"

    Buf = Buf & "@a|start|path=" & p & vbLf

    ' --- 1. Създаваме файл ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "to be killed"
    Close #f
    Buf = Buf & "@b|created|dir=" & Dir(p) & vbLf

    ' --- 2. Kill го ---
    Buf = Buf & "@c|before_kill" & vbLf
    On Error Resume Next
    Err.Clear
    Kill p
    Buf = Buf & "@d|after_kill|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    On Error GoTo 0

    ' --- 3. Dir след Kill ---
    Buf = Buf & "@e|dir_after=[" & Dir(p) & "]" & vbLf

    ' --- 4. Kill несъществуващ ---
    On Error Resume Next
    Err.Clear
    Kill Environ("TEMP") & "\vba_no_such_kill.txt"
    Buf = Buf & "@f|kill_missing|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    On Error GoTo 0

    ' --- 5. Kill на ОТВОРЕН файл ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "locked"
    Buf = Buf & "@g|reopened" & vbLf
    On Error Resume Next
    Err.Clear
    Kill p
    Buf = Buf & "@h|kill_open_file|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    Close #f
    On Error GoTo 0
    Buf = Buf & "@i|closed" & vbLf

    ' --- 6. Kill след Close (вече трябва да работи) ---
    On Error Resume Next
    Err.Clear
    Kill p
    Buf = Buf & "@j|kill_after_close|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    On Error GoTo 0

    Buf = Buf & "@k|dir_final=[" & Dir(p) & "]" & vbLf
    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
