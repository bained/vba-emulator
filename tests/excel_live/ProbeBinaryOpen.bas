Option Explicit

' Probe #17: Open For Binary — трие ли файла?
'
' Хипотеза: Binary НЕ трие (за разлика от Output).
' Проверка: пишем 8 байта, после отваряме Binary и пишем 4 → каква е LOF?

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim d As Double
    Dim lv As Long
    Dim got As Double

    Buf = ""
    p = Environ("TEMP") & "\vba_bin17.dat"

    ' --- Т1: създаваме файл с Output, после го отваряме Binary ---
    f = FreeFile
    Open p For Output As #f
    Close #f
    Buf = Buf & "@t1|created_by_output|lof_before=" & CStr(FileLen(p)) & vbLf

    ' --- Т2: Binary + Write 8 байта (Double) ---
    d = 1.5
    f = FreeFile
    Open p For Binary As #f
    Put #f, , d
    Buf = Buf & "@t2|after_double|lof=" & CStr(LOF(f)) & vbLf
    Close #f
    Buf = Buf & "@t2|file_len=" & CStr(FileLen(p)) & vbLf

    ' --- Т3: Binary + Write 4 байта (Long). Трие ли предишните 8? ---
    lv = 42
    f = FreeFile
    Open p For Binary As #f
    Put #f, , lv
    Buf = Buf & "@t3|after_long|lof=" & CStr(LOF(f)) & vbLf
    Close #f
    Buf = Buf & "@t3|file_len=" & CStr(FileLen(p)) & vbLf

    ' --- Т4: четем първите 8 байта като Double — стари или нови? ---
    got = 0
    f = FreeFile
    Open p For Binary As #f
    Get #f, , got
    Buf = Buf & "@t4|first_double=" & CStr(got) & vbLf
    Buf = Buf & "@t4|lof=" & CStr(LOF(f)) & vbLf
    Close #f

    ' --- Т5: Binary на НЕСЪЩЕСТВУВАЩ файл — създава ли го? ---
    On Error Resume Next
    Err.Clear
    f = FreeFile
    Open Environ("TEMP") & "\vba_bin17_new.dat" For Binary As #f
    Buf = Buf & "@t5|open_new|err=" & CStr(Err.Number) & "|lof=" & CStr(LOF(f)) & vbLf
    Err.Clear
    Close #f
    On Error GoTo 0
    Buf = Buf & "@t5|dir=" & Dir(Environ("TEMP") & "\vba_bin17_new.dat") & vbLf

    ' --- Т6: Output ТРИЕ ли? (контрола) ---
    d = 1.5
    f = FreeFile
    Open p For Binary As #f
    Put #f, , d
    Close #f
    Buf = Buf & "@t6|binary_8b|lof=" & CStr(FileLen(p)) & vbLf
    f = FreeFile
    Open p For Output As #f
    Close #f
    Buf = Buf & "@t6|output_after|lof=" & CStr(FileLen(p)) & vbLf

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
