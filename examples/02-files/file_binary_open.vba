Option Explicit

' Probe #17 (for the emulator): Open For Binary - does it truncate?

Sub Main()
    Dim p As String
    Dim f As Integer
    Dim d As Double
    Dim lv As Long
    Dim got As Double

    p = Environ("TEMP") & "\vba_bin17.dat"

    f = FreeFile
    Open p For Output As #f
    Close #f
    Debug.Print "@t1|created_by_output|lof_before=" & CStr(FileLen(p))

    d = 1.5
    f = FreeFile
    Open p For Binary As #f
    Put #f, , d
    Debug.Print "@t2|after_double|lof=" & CStr(LOF(f))
    Close #f
    Debug.Print "@t2|file_len=" & CStr(FileLen(p))

    lv = 42
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Debug.Print "@t3|after_long|lof=" & CStr(LOF(f))
    Close #f
    Debug.Print "@t3|file_len=" & CStr(FileLen(p))

    got = 0
    f = FreeFile
    Open p For Binary As #f
    Get #f, , got
    Debug.Print "@t4|first_double=" & CStr(got)
    Debug.Print "@t4|lof=" & CStr(LOF(f))
    Close #f

    On Error Resume Next
    Err.Clear
    f = FreeFile
    Open Environ("TEMP") & "\vba_bin17_new.dat" For Binary As #f
    Debug.Print "@t5|open_new|err=" & CStr(Err.Number) & "|lof=" & CStr(LOF(f))
    Err.Clear
    Close #f
    On Error GoTo 0
    Debug.Print "@t5|dir=" & Dir(Environ("TEMP") & "\vba_bin17_new.dat")

    d = 1.5
    f = FreeFile
    Open p For Binary As #f
    Put #f, , d
    Close #f
    Debug.Print "@t6|binary_8b|lof=" & CStr(FileLen(p))
    f = FreeFile
    Open p For Output As #f
    Close #f
    Debug.Print "@t6|output_after|lof=" & CStr(FileLen(p))

    Debug.Print "@DONE"
End Sub
