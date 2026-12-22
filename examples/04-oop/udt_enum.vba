' UDT (`Type ... End Type`) and Enum - as in real VBA.
' Check with: vba-emulator examples/04-oop/udt_enum.vba Main

Option Explicit

' --- User-defined type ---
Public Type Point
    x As Long
    y As Long
End Type

' Nested UDT + field types
Public Type Person
    name As String
    age As Long
    born As Date
    location As Point
    salary As Double
End Type

' Fixed-length string (`* 8`) - a heuristic for a postal code
Public Type Address
    zip As String * 8
    city As String
End Type

' --- Enumerated type ---
Public Enum Color
    Red            ' 0
    Green          ' 1
    Blue = 10      ' 10
    Cyan           ' 11  (auto-increment)
End Enum

Public Enum Status
    Active = -1    ' like vbTrue
    Inactive = 0
    Pending        ' 1
End Enum


Sub Main()
    Debug.Print "=== Point ==="
    Dim p As Point
    p.x = 3
    p.y = 4
    Debug.Print "p = (" & p.x & ", " & p.y & ")"
    Debug.Print "TypeName(p) = " & TypeName(p)

    Debug.Print "=== Person (nested UDT + date) ==="
    Dim u As Person
    u.name = "Ivan Petrov"
    u.age = 42
    u.born = #1/15/1982#
    u.location.x = 100
    u.location.y = 200
    u.salary = 2500.5
    Debug.Print u.name & ", " & u.age & " years, born " & Year(u.born)
    Debug.Print "location = (" & u.location.x & ", " & u.location.y & ")"
    Debug.Print "salary = " & Format(u.salary, "0.00")

    Debug.Print "=== Address (fixed-length) ==="
    Dim a As Address
    a.zip = "1000"
    a.city = "Sofia"
    Debug.Print a.zip & " " & a.city

    Debug.Print "=== Enum: auto-increment ==="
    Debug.Print "Red=" & Red & " Green=" & Green & " Blue=" & Blue & " Cyan=" & Cyan

    Debug.Print "=== Enum: qualified + negative ==="
    Debug.Print "Color.Red=" & Color.Red & " Color.Blue=" & Color.Blue
    Debug.Print "Active=" & Status.Active & " Pending=" & Status.Pending

    Debug.Print "=== Enum in Select Case ==="
    Dim c As Long
    c = Blue
    Select Case c
        Case Red
            Debug.Print "the colour is red"
        Case Green
            Debug.Print "the colour is green"
        Case Blue
            Debug.Print "the colour is blue"
        Case Cyan
            Debug.Print "the colour is cyan"
    End Select

    Debug.Print "=== UDT passed as a parameter ==="
    Call PrintPoint(p)

    Debug.Print "=== UDT in an array ==="
    Dim pts(1 To 2) As Variant
    pts(1) = p
    Dim q As Point
    q.x = 50
    q.y = 60
    pts(2) = q
    Dim i As Long
    For i = 1 To 2
        Debug.Print "pts(" & i & ") = (" & pts(i).x & ", " & pts(i).y & ")"
    Next i
End Sub

' A UDT as a parameter - VBA passes it ByRef by default.
Sub PrintPoint(pt As Point)
    Debug.Print "  [PrintPoint] (" & pt.x & ", " & pt.y & ")"
End Sub
