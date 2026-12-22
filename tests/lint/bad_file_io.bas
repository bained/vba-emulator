Option Explicit

' L9/L10: Print # грешки, измерени в реален Excel.
' Тук трябва да се хванат и двете, БЕЗ да се хване Debug.Print.

Sub BadFilePrint()
    Dim f As Integer

    ' ❌ L9: запетая между аргументите на Print #
    Print #f, "A", "B"

    ' ❌ L10: Print # без аргументи
    Print #f

    ' ✅ Debug.Print приема запетая (не е L9)
    Debug.Print "A", "B"

    ' ✅ Print # със ; е валиден
    Print #f, "A"; "B"
End Sub
