Option Explicit

' Probe #8: FileLen семантика. БЕЗ Kill (той висеше в предишен probe).

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer

    Buf = ""
    p = Environ("TEMP") & "\vba_flen.txt"

    ' --- 1. Създаваме и затваряме ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "12345"
    Close #f
    Buf = Buf & "@after_close|" & CStr(FileLen(p)) & vbLf

    ' --- 2. Отваряме за четене ---
    f = FreeFile
    Open p For Input As #f
    Buf = Buf & "@open_lof|" & CStr(LOF(f)) & vbLf
    Buf = Buf & "@open_flen|" & CStr(FileLen(p)) & vbLf
    Close #f

    ' --- 3. Close без номер ---
    Buf = Buf & "@close2_flen|" & CStr(FileLen(p)) & vbLf

    ' --- 4. Dir ---
    Buf = Buf & "@dir|" & Dir(p) & vbLf

    ' --- 5. Overwrite ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "ab"
    Close #f
    Buf = Buf & "@overwrite|" & CStr(FileLen(p)) & vbLf

    ' --- 6. Append ---
    f = FreeFile
    Open p For Append As #f
    Print #f, "cd"
    Close #f
    Buf = Buf & "@append|" & CStr(FileLen(p)) & vbLf

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
