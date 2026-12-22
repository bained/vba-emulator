Option Explicit

' Чист код — линтерът НЕ трябва да намери проблеми.

' `Private Enum` — `Public Enum` в .bas кара Excel да виси (L8).
Private Enum Color
    Red
    Green
    Blue = 10
End Enum

Private Type Point
    x As Long
    y As Long
End Type

Sub GoodCode()
    Dim x As Long
    Dim y As Long
    Dim n As Long
    Dim d As Double
    Dim p As Point

    x = 5
    y = x * 2
    n = 40000          ' Long — няма overflow
    d = 0
    Debug.Print x + y + n
    Debug.Print CLng(1) / 1
    p.x = 1
    p.y = 2
    Debug.Print p.x + p.y
    Debug.Print Red, Green, Blue
End Sub
