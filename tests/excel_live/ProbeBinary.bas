Option Explicit

' Probe #14: Get # / Put # — ТОЧНИЯТ binary формат.
'
' Целта е да измерим:
'   1. Колко байта пише Put # за Long / Integer / Double / Boolean / String
'   2. Какъв е редът на байтовете (little-endian?)
'   3. Какво връща Get # след края на файла
'   4. Len() на променлива от всеки тип
'   5. Какво става с Get # на String (фиксиран / динамичен)
'
' ВАЖНО: за да видим байтовете, четем после файла с Line Input/Input
' (текстово) и показваме дължината + hex чрез Asc().

Public Function RunProbe() As String
    Dim Buf As String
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
    Dim gs As String
    Dim n As Long
    Dim ch As String
    Dim hexOut As String
    Dim i As Long

    Buf = ""
    p = Environ("TEMP") & "\vba_bin.dat"

    ' ================================================================
    ' Т1: Len() на типовете
    ' ================================================================
    Buf = Buf & "@len|Long=" & CStr(Len(lv)) & vbLf
    Buf = Buf & "@len|Integer=" & CStr(Len(iv)) & vbLf
    Buf = Buf & "@len|Double=" & CStr(Len(dv)) & vbLf
    Buf = Buf & "@len|Boolean=" & CStr(Len(bv)) & vbLf
    Buf = Buf & "@len|String_dyn=" & CStr(Len(sv)) & vbLf
    sv = "ABCDE"
    Buf = Buf & "@len|String5=" & CStr(Len(sv)) & vbLf

    ' ================================================================
    ' Т2: Put # Long и Get # обратно
    ' ================================================================
    lv = 305419896          ' 0x12345678
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    n = LOF(f)
    Buf = Buf & "@t2|put_long|lof=" & CStr(n) & vbLf
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, , got
    Buf = Buf & "@t2|get_long=" & CStr(got) & vbLf
    Close #f

    ' ================================================================
    ' Т3: Put # Integer
    ' ================================================================
    iv = 258                ' 0x0102
    f = FreeFile
    Open p For Binary As #f
    Put #f, , iv
    Buf = Buf & "@t3|put_int|lof=" & CStr(LOF(f)) & vbLf
    Close #f

    ' ================================================================
    ' Т4: Put # Double
    ' ================================================================
    dv = 1.5
    f = FreeFile
    Open p For Binary As #f
    Put #f, , dv
    Buf = Buf & "@t4|put_dbl|lof=" & CStr(LOF(f)) & vbLf
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, , gd
    Buf = Buf & "@t4|get_dbl=" & CStr(gd) & vbLf
    Close #f

    ' ================================================================
    ' Т5: Put # Boolean
    ' ================================================================
    bv = True
    f = FreeFile
    Open p For Binary As #f
    Put #f, , bv
    Buf = Buf & "@t5|put_bool|lof=" & CStr(LOF(f)) & vbLf
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Get #f, , gb
    Buf = Buf & "@t5|get_bool=" & CStr(gb) & vbLf
    Close #f

    ' ================================================================
    ' Т6: Put # String (динамичен) — колко байта?
    ' ================================================================
    s2 = "ABCDE"
    f = FreeFile
    Open p For Binary As #f
    Put #f, , s2
    Buf = Buf & "@t6|put_str5|lof=" & CStr(LOF(f)) & vbLf
    Close #f

    ' ================================================================
    ' Т7: Get # String след Put # String
    ' ================================================================
    gs = ""
    f = FreeFile
    Open p For Binary As #f
    Get #f, , gs
    Buf = Buf & "@t7|get_str=[" & gs & "]|len=" & CStr(Len(gs)) & vbLf
    Close #f

    ' ================================================================
    ' Т8: Get # след края на файла
    ' ================================================================
    lv = 42
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Close #f
    f = FreeFile
    Open p For Binary As #f
    On Error Resume Next
    Err.Clear
    Get #f, , got
    Buf = Buf & "@t8|first_ok=" & CStr(got) & "|lof=" & CStr(LOF(f)) & vbLf
    got = -999
    Get #f, , got
    Buf = Buf & "@t8|past_eof|val=" & CStr(got) & "|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    Close #f
    On Error GoTo 0

    ' ================================================================
    ' Т9: Seek + Get на позиция
    ' ================================================================
    lv = 11
    iv = 22
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Put #f, , iv
    Buf = Buf & "@t9|two_puts|lof=" & CStr(LOF(f)) & vbLf
    Close #f

    f = FreeFile
    Open p For Binary As #f
    Seek #f, 5               ' след първия Long (4 байта)
    Get #f, , got
    Buf = Buf & "@t9|seek5_get_int_as_long=" & CStr(got) & vbLf
    Close #f

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
