Option Explicit

' Probe: Select Case с Enum и диапазони в реален Excel.
'
' ВАЖНО: Enum е PRIVATE. `Public Enum` в .bas кара Excel да отвори VBE
' диалог и COM `Run` виси (проверено). `Private Enum` работи.
'
' Връща целия изход като един низ, защото excel-func.ps1 чете през COM
' (Debug.Print отива в Immediate Window и не се хваща).

Private Enum Color
    Red
    Green
    Blue = 10
    Cyan
End Enum

Private Enum Status
    Active = -1
    Inactive = 0
    Pending = 1
End Enum

Public Function RunProbe() As String
    RunProbe = T1() & T4() & T5() & T9() & T10()
End Function

' 1) прости стойности
Private Function T1() As String
    Dim i As Long
    Dim o As String
    For i = 1 To 3
        Select Case i
            Case 1
                o = o & "@s1|" & CStr(i) & " => one" & vbLf
            Case 2
                o = o & "@s1|" & CStr(i) & " => two" & vbLf
            Case Else
                o = o & "@s1|" & CStr(i) & " => other" & vbLf
        End Select
    Next i
    T1 = o
End Function

' 4) Enum членове без квалификация
Private Function T4() As String
    Dim k As Long
    Dim o As String
    For k = 0 To 3
        Select Case k
            Case Red
                o = o & "@s4|" & CStr(k) & " => Red" & vbLf
            Case Green
                o = o & "@s4|" & CStr(k) & " => Green" & vbLf
            Case Blue
                o = o & "@s4|" & CStr(k) & " => Blue" & vbLf
            Case Cyan
                o = o & "@s4|" & CStr(k) & " => Cyan" & vbLf
        End Select
    Next k
    o = o & "@s4|Blue value => " & CStr(Blue) & vbLf
    T4 = o
End Function

' 5) Enum диапазон: Case Red To Green
Private Function T5() As String
    Dim k As Long
    Dim o As String
    For k = 0 To 2
        Select Case k
            Case Red To Green
                o = o & "@s5|" & CStr(k) & " => Red..Green" & vbLf
            Case Blue To Cyan
                o = o & "@s5|" & CStr(k) & " => Blue..Cyan" & vbLf
            Case Else
                o = o & "@s5|" & CStr(k) & " => else" & vbLf
        End Select
    Next k
    T5 = o
End Function

' 9) Enum с квалификация
Private Function T9() As String
    Dim k As Long
    Dim o As String
    For k = 0 To 1
        Select Case k
            Case Color.Red
                o = o & "@s9|" & CStr(k) & " => Color.Red" & vbLf
            Case Color.Green
                o = o & "@s9|" & CStr(k) & " => Color.Green" & vbLf
        End Select
    Next k
    T9 = o
End Function

' 10) отрицателни стойности
Private Function T10() As String
    Dim k As Long
    Dim o As String
    For k = -1 To 1
        Select Case k
            Case Active
                o = o & "@s10|" & CStr(k) & " => Active(-1)" & vbLf
            Case Inactive
                o = o & "@s10|" & CStr(k) & " => Inactive(0)" & vbLf
            Case Pending
                o = o & "@s10|" & CStr(k) & " => Pending(1)" & vbLf
        End Select
    Next k
    T10 = o
End Function
