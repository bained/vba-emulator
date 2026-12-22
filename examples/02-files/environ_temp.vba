Option Explicit

' Example: Environ("TEMP") for a path - the most common use in real code.
'
' In the EMULATOR `Environ("TEMP")` is redirected to the sandbox
' ($TEMP/vba_sandbox), so VBA code does not write into the user's folder.
' Real Excel returns the real %TEMP%. Both cases WORK.

Sub Main()
    Dim p As String
    Dim f As Integer
    Dim s As String

    Debug.Print "@TEMP=" & Environ("TEMP")
    Debug.Print "@CurDir=" & CurDir()

    ' Typical real code: a file in TEMP, then read it back
    p = Environ("TEMP") & "\report.txt"

    f = FreeFile
    Open p For Output As #f
    Print #f, "line one"
    Print #f, "line two"
    Close #f

    Debug.Print "@written|FileLen=" & CStr(FileLen(p))
    Debug.Print "@Dir=" & Dir(p)

    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, s
        Debug.Print "@read=" & s
    Loop
    Close #f

    Debug.Print "@DONE"
End Sub
