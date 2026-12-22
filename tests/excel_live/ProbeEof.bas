Option Explicit

' Probe #10: EOF семантика — след коя операция става True?
'
' Това е важно, защото новата логика „остават само разделители = EOF“
' може да е грешна при празни редове.

Public Function RunProbe() As String
    Dim Buf As String
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim a As String
    Dim b As String
    Dim n As Long

    Buf = ""
    p = Environ("TEMP") & "\vba_eof.txt"

    ' --- Т1: един ред, Line Input, кога става EOF? ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "only"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Buf = Buf & "@T1|before=" & CStr(EOF(f)) & vbLf
    Line Input #f, s
    Buf = Buf & "@T1|after_line_input|eof=" & CStr(EOF(f)) & vbLf
    Close #f

    ' --- Т2: един ред, Input #, кога става EOF? (знаем: веднага) ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "only"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a
    Buf = Buf & "@T2|after_input|eof=" & CStr(EOF(f)) & vbLf
    Close #f

    ' --- Т3: ПРАЗЕН ред в края — Line Input вижда ли го? ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "line1";
    Print #f, ""
    Print #f, "line3"
    Close #f
    f = FreeFile
    Open p For Input As #f
    n = 0
    Do While Not EOF(f)
        Line Input #f, s
        n = n + 1
        Buf = Buf & "@T3|" & CStr(n) & "=[" & s & "]" & vbLf
    Loop
    Buf = Buf & "@T3|count=" & CStr(n) & vbLf
    Close #f

    ' --- Т4: файл само с CRLF ---
    f = FreeFile
    Open p For Output As #f
    Close #f
    f = FreeFile
    Open p For Input As #f
    Buf = Buf & "@T4|empty_file_eof=" & CStr(EOF(f)) & vbLf
    Close #f

    ' --- Т5: два реда — EOF след първия? ---
    f = FreeFile
    Open p For Output As #f
    Write #f, "r1"
    Write #f, "r2"
    Close #f
    f = FreeFile
    Open p For Input As #f
    Input #f, a
    Buf = Buf & "@T5|after_first|eof=" & CStr(EOF(f)) & "|a=" & a & vbLf
    Input #f, b
    Buf = Buf & "@T5|after_second|eof=" & CStr(EOF(f)) & "|b=" & b & vbLf
    Close #f

    ' --- Т6: Print #f, "" — празен ред, Line Input го вижда ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "a"
    Print #f, ""
    Print #f, "b"
    Close #f
    f = FreeFile
    Open p For Input As #f
    n = 0
    Do While Not EOF(f)
        Line Input #f, s
        n = n + 1
        If n <= 5 Then
            Buf = Buf & "@T6|" & CStr(n) & "=[" & s & "]" & vbLf
        End If
    Loop
    Buf = Buf & "@T6|count=" & CStr(n) & vbLf
    Close #f

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
