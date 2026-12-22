Option Explicit

' Probe #14 (for the emulator): Get # / Put # binary format.
' Same code as tests/excel_live/ProbeBinary.bas, but with Debug.Print.

Sub Main()
    Dim p As String
    Dim f As Integer
    Dim lv As Long
    Dim iv As Integer
    Dim dv As Double
    Dim bv As Boolean
    Dim sv As String
    Dim s2 As String
    Dim got As Long
    Dim gd As Double
    Dim gb As Boolean

    p = Environ("TEMP") & "\vba_bin.dat"

    Debug.Print "@len|Long=" & CStr(Len(lv))
    Debug.Print "@len|Integer=" & CStr(Len(iv))
    Debug.Print "@len|Double=" & CStr(Len(dv))
    Debug.Print "@len|Boolean=" & CStr(Len(bv))
    Debug.Print "@len|String_dyn=" & CStr(Len(sv))
    sv = "ABCDE"
    Debug.Print "@len|String5=" & CStr(Len(sv))

    ' --- T2: Long round-trip ---
    lv = 305419896
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Debug.Print "@t2|put_long|lof=" & CStr(LOF(f))
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, , got
    Debug.Print "@t2|get_long=" & CStr(got)
    Close #f

    ' --- T3: Integer ---
    iv = 258
    f = FreeFile
    Open p For Binary As #f
    Put #f, , iv
    Debug.Print "@t3|put_int|lof=" & CStr(LOF(f))
    Close #f

    ' --- T4: Double ---
    dv = 1.5
    f = FreeFile
    Open p For Binary As #f
    Put #f, , dv
    Debug.Print "@t4|put_dbl|lof=" & CStr(LOF(f))
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, , gd
    Debug.Print "@t4|get_dbl=" & CStr(gd)
    Close #f

    ' --- T5: Boolean ---
    bv = True
    f = FreeFile
    Open p For Binary As #f
    Put #f, , bv
    Debug.Print "@t5|put_bool|lof=" & CStr(LOF(f))
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, , gb
    Debug.Print "@t5|get_bool=" & CStr(gb)
    Close #f

    ' --- T6: String 5 ---
    s2 = "ABCDE"
    f = FreeFile
    Open p For Binary As #f
    Put #f, , s2
    Debug.Print "@t6|put_str5|lof=" & CStr(LOF(f))
    Close #f

    ' --- T8: Get past the end ---
    lv = 42
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Close #f
    f = FreeFile
    Open p For Binary As #f
    Get #f, , got
    Debug.Print "@t8|first_ok=" & CStr(got) & "|lof=" & CStr(LOF(f))
    Close #f

    ' --- T9: Seek + Get ---
    lv = 11
    iv = 22
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Put #f, , iv
    Debug.Print "@t9|two_puts|lof=" & CStr(LOF(f))
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Seek #f, 5
    Get #f, , got
    Debug.Print "@t9|seek5_get=" & CStr(got)
    Close #f

    Debug.Print "@DONE"
End Sub
