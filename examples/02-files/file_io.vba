Option Explicit

' Example of file I/O - works in the emulator and in Excel.
' The semantics were measured against real Excel (2026-12-21).

Sub Main()
    Dim p As String
    Dim f As Integer
    Dim s As String
    Dim n As Long

    p = "demo.txt"

    ' --- Writing ---
    f = FreeFile
    Open p For Output As #f
    Print #f, "line one"
    Print #f, "line "; "two (glued)"
    Write #f, "csv"; 42; True
    Close #f

    ' --- Reading ---
    f = FreeFile
    Open p For Input As #f
    n = 0
    Do While Not EOF(f)
        Line Input #f, s
        n = n + 1
        Debug.Print CStr(n) & ": " & s
    Loop
    Close #f

    Debug.Print "total lines: " & CStr(n)
End Sub
