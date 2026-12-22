Option Explicit

' Probe #2: семантиката на Print # — разделители ; и , и висящи.
' Връща hex на файла, за да видим ТОЧНИТЕ байтове.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim hx As String

    Buf = ""
    p = Environ("TEMP") & "\vba_io_sep.txt"

    ' --- Т1: semicolon между два аргумента ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "A"; "B"
    Close #f
    Buf = Buf & "@T1|" & HexFile(p) & vbLf

    ' --- Т2: comma между два аргумента ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "A", "B"
    Close #f
    Buf = Buf & "@T2|" & HexFile(p) & vbLf

    ' --- Т3: един аргумент ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "A"
    Close #f
    Buf = Buf & "@T3|" & HexFile(p) & vbLf

    ' --- Т4: без аргументи ---
    f = FreeFile
    Open p For Output As #f
    Print #f
    Close #f
    Buf = Buf & "@T4|" & HexFile(p) & vbLf

    ' --- Т5: два аргумента с ; после последния ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "A"; "B";
    Close #f
    Buf = Buf & "@T5|" & HexFile(p) & vbLf

    ' --- Т6: числа и bool ---
    f = FreeFile
    Open p For Output As #f
    Print #f, 42
    Print #f, 3.14
    Print #f, True
    Close #f
    Buf = Buf & "@T6|" & HexFile(p) & vbLf

    ' --- Т7: Write # низ ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "A"; "B"
    Close #f
    Buf = Buf & "@T7|" & HexFile(p) & vbLf

    ' --- Т8: Write # число и bool и дата ---
    f = FreeFile
    Open p For Output As #f
    Write #f, 42
    Write #f, True
    Write #f, False
    Close #f
    Buf = Buf & "@T8|" & HexFile(p) & vbLf

    ' --- Т9: Write # низ с кавичка вътре ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "he said ""hi"""
    Close #f
    Buf = Buf & "@T9|" & HexFile(p) & vbLf

    ' --- Т10: Print # две точки и запетаи последователно ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "A";
    Print #f, "B"
    Close #f
    Buf = Buf & "@T10|" & HexFile(p) & vbLf

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function

' Връща шестнадесетично съдържание на файла (до 120 байта).
Private Function HexFile(ByVal path As String) As String
    Dim f As Integer
    Dim ch As String
    Dim res As String
    Dim cnt As Long

    res = ""
    cnt = 0
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        If cnt >= 120 Then Exit Do
        ' `Input(1, #f)` чете 1 символ — не изисква Binary/Get.
        res = res & Right$("0" & Hex$(Asc(Input(1, #f))), 2)
        cnt = cnt + 1
    Loop
    Close #f
    HexFile = CStr(cnt) & ":" & res
End Function
