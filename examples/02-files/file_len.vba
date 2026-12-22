Option Explicit

' Probe #8 (for the emulator): FileLen semantics.
' Same code as tests/excel_live/ProbeFileLen.bas, but with Debug.Print
' (so the output can be diffed directly).

Sub Main()
    Dim p As String
    Dim f As Integer

    p = "vba_flen.txt"

    f = FreeFile
    Open p For Output As #f
    Print #f, "12345"
    Close #f
    Debug.Print "@after_close|" & CStr(FileLen(p))

    f = FreeFile
    Open p For Input As #f
    Debug.Print "@open_lof|" & CStr(LOF(f))
    Debug.Print "@open_flen|" & CStr(FileLen(p))
    Close #f

    Debug.Print "@close2_flen|" & CStr(FileLen(p))
    Debug.Print "@dir|" & Dir(p)

    f = FreeFile
    Open p For Output As #f
    Print #f, "ab"
    Close #f
    Debug.Print "@overwrite|" & CStr(FileLen(p))

    f = FreeFile
    Open p For Append As #f
    Print #f, "cd"
    Close #f
    Debug.Print "@append|" & CStr(FileLen(p))

    Debug.Print "@DONE"
End Sub
