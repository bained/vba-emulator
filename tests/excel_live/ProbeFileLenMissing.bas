Option Explicit

' Probe #13: САМО FileLen на липсващ файл.
' Изолираме го напълно, за да видим дали виси.

Public Function RunProbe() As String
    Dim Buf As String

    Buf = "@a|start" & vbLf

    On Error Resume Next
    Err.Clear
    Buf = Buf & "@b|before_flen" & vbLf
    Dim r As Long
    r = FileLen("C:\this_path_does_not_exist_12345\no.txt")
    Buf = Buf & "@c|flen=" & CStr(r) & "|err=" & CStr(Err.Number) & vbLf
    Err.Clear
    On Error GoTo 0

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
