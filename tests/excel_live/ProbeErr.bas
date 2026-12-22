Option Explicit

' Probe: Err.Raise / On Error в РЕАЛЕН Excel.
'
' ВАЖНО: този файл НЕ ползва file I/O (`Open #` / `Print #`) - емулаторът
' умишлено не ги поддържа (тестовете не бива да пишат файлове). Вместо това
' RunProbe е Function и връща целия изход като един низ; PowerShell го чете.

Public Data As Collection

Private Sub P(ByVal s As String)
    Debug.Print s
    On Error Resume Next
    If Not (Data Is Nothing) Then Data.Add s
    On Error GoTo 0
End Sub

Public Function RunProbe() As String
    Set Data = New Collection
    On Error GoTo Fatal

    P "@a|преди T1"
    T1_CustomRaise
    P "@b|след T1"
    T2_RaiseNumberOnly
    P "@c|след T2"
    T3_VbObjectError
    P "@d|след T3"
    T4_GoToHandlerResumeNext
    P "@e|след T4"
    T5_GoToZeroDisables
    P "@f|след T5"
    T6_Nested
    P "@g|след T6"
    T7_StandardErrors
    P "@h|след T7"
    T8_Unhandled
    P "@i|след T8"
    P "@DONE"

    RunProbe = JoinAll()
    Exit Function
Fatal:
    P "@FATAL => " & CStr(Err.Number) & " [" & Err.Description & "]"
    RunProbe = JoinAll()
End Function

Private Function JoinAll() As String
    Dim i As Long
    Dim s As String
    s = ""
    For i = 1 To Data.Count
        If i > 1 Then s = s & vbLf
        s = s & Data(i)
    Next i
    JoinAll = s
End Function

' 1) Err.Raise с custom номер + source + description
Private Sub T1_CustomRaise()
    Dim n As Long, src As String, d As String
    On Error Resume Next
    Err.Raise 5000, "MySource", "My custom message"
    n = Err.Number
    src = Err.Source
    d = Err.Description
    P "@e1|Raise 5000 Number => " & CStr(n)
    P "@e1|Source => [" & src & "]"
    P "@e1|Description => [" & d & "]"
    Err.Clear
    On Error GoTo 0
End Sub

' 2) Err.Raise само с номер
Private Sub T2_RaiseNumberOnly()
    Dim n As Long, src As String, d As String
    On Error Resume Next
    Err.Raise 4321
    n = Err.Number
    src = Err.Source
    d = Err.Description
    P "@e2|Raise 4321 Number => " & CStr(n)
    P "@e2|Source => [" & src & "]"
    P "@e2|Description => [" & d & "]"
    Err.Clear
    On Error GoTo 0
End Sub

' 3) vbObjectError
Private Sub T3_VbObjectError()
    Dim n As Long, src As String, d As String
    On Error Resume Next
    Err.Raise vbObjectError + 513, "App", "Business rule violated"
    n = Err.Number
    src = Err.Source
    d = Err.Description
    P "@e3|vbObjectError => " & CStr(vbObjectError)
    P "@e3|vbObjectError+513 => " & CStr(n)
    P "@e3|Source => [" & src & "]"
    P "@e3|Description => [" & d & "]"
    Err.Clear
    On Error GoTo 0
End Sub

' 4) On Error GoTo handler + Resume Next
'
' Очаквано поведение на VBA (проверено в Excel): `НЕ БИВА да стигне тук`
' СЕ ИЗПИСВА, защото `Resume Next` продължава на СЛЕДВАЩИЯ ред след грешката,
' който в този код е точно P "@e4|НЕ БИВА да стигне тук". Етикетът е подвеждащ —
' това Е правилното поведение, не грешка.
Private Sub T4_GoToHandlerResumeNext()
    Dim z As Double
    On Error GoTo H
    z = 1 / ZeroVar()
    P "@e4|НЕ БИВА да стигне тук"
    Exit Sub
H:
    P "@e4|handler Number => " & CStr(Err.Number)
    Resume Next
End Sub

Private Function ZeroVar() As Double
    ZeroVar = 0
End Function

' 5) On Error GoTo 0
Private Sub T5_GoToZeroDisables()
    Dim n As Long
    On Error Resume Next
    P "@e5|преди => " & CStr(Err.Number)
    Err.Raise 7000, , "x"
    n = Err.Number
    P "@e5|след Raise => " & CStr(n)
    Err.Clear
    n = Err.Number
    On Error GoTo 0
    P "@e5|след Clear => " & CStr(n)
End Sub

' 6) Вложено
Private Sub T6_Nested()
    Dim n As Long
    On Error Resume Next
    Call ThrowIt
    n = Err.Number
    P "@e6|вложено Number => " & CStr(n)
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub ThrowIt()
    Err.Raise 9001, "Inner", "inner boom"
End Sub

' 7) Стандартни VBA грешки
' ВАЖНО: всички `Dim` са в НАЧАЛОТО - Excel не приема `Dim` след изпълним код.
Private Sub T7_StandardErrors()
    Dim num As Long
    Dim arr(1 To 2) As Long
    Dim div As Double
    Dim idx As Long
    Dim d As Double
    Dim k As Long

    div = 0
    idx = 5

    On Error Resume Next
    d = 1 / div
    num = Err.Number
    P "@e7|1/0 => " & CStr(num)
    Err.Clear

    k = arr(idx)
    num = Err.Number
    P "@e7|out of range => " & CStr(num)
    Err.Clear
    On Error GoTo 0
End Sub

' 8) Handler вижда ли custom Raise
Private Sub T8_Unhandled()
    On Error GoTo H
    Err.Raise 6001, "S", "unhandled test"
H:
    P "@e8|handler Number => " & CStr(Err.Number)
End Sub
