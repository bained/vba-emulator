Option Explicit

' Умишлено счупен код — за тест на линтера (lint).
' Тук трябва да се хванат L1, L2, L3, L4, L8.

Sub BadCode()
    x = 5                              ' L2: недекларирана x
    Debug.Print y                      ' L2: недекларирана y
    z = 1 / 0                          ' L3: деление на 0 с литерал
    Dim n As Integer
    n = 40000                          ' L4: Integer overflow
End Sub

' L1: Enum СЛЕД процедура (Excel: "Only comments may appear after End Sub")
' L8: Public Enum в .bas (Excel ВИСИ при COM Application.Run)
Public Enum Color
    Red
    Green
End Enum
