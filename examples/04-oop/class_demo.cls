' ==========================================================
' Пример: VBA Class Module (.cls)
' Може да се импортира в реален Excel VBA editor и работи.
' Нашият интерпретатор парсва този файл успешно (без реален OO,
' процедурите са достъпни за извикване по име).
' ==========================================================

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCounter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mCount As Long

Public Sub Increment()
    mCount = mCount + 1
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Let Count(ByVal v As Long)
    mCount = v
End Property

Private Function DoubleValue(n As Long) As Long
    DoubleValue = n * 2
End Function

Public Function Report() As String
    Report = "Count = " & CStr(mCount) & ", doubled = " & CStr(DoubleValue(mCount))
End Function
