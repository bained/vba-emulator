Option Explicit

' ============================================================================
' Реален тест: вика функции от modFunctions.bas (реален проект).
'
' НЕ копираме кода — зареждаме истинския модул и викаме функциите му.
' Това показва какво РЕАЛНО липсва, не хипотетично.
' ============================================================================

Sub Main()
    Debug.Print "@start"

    T "fnIsDate(""15.01.2024"")", CStr(fnIsDate("15.01.2024"))
    T "fnIsDate(""hello"")", CStr(fnIsDate("hello"))
    T "fnIsDigit(""12345"")", CStr(fnIsDigit("12345"))
    T "fnIsDigit(""12a45"")", CStr(fnIsDigit("12a45"))
    T "fnStrNotEmpty(""abc"")", CStr(fnStrNotEmpty("abc"))
    T "fnStrNotEmpty(""  "")", CStr(fnStrNotEmpty("  "))
    T "fnIsInt(42)", CStr(fnIsInt(42))
    T "fnIsInt(3.5)", CStr(fnIsInt(3.5))

    ' Масиви
    Dim a1 As Variant
    a1 = Array(10, 20, 30)
    T "fnArrayLen(arr 3 el)", CStr(fnArrayLen(a1))
    T "fnIsArrayAllocated(arr)", CStr(fnIsArrayAllocated(a1))
    T "fnArrIs2d(arr 1D)", CStr(fnArrIs2d(a1))

    Dim a2 As Variant
    a2 = Array(Array(1, 2), Array(3, 4))
    T "fnArrIs2d(arr of arr)", CStr(fnArrIs2d(a2))

    ' Дати
    T "fnIsoWeekNumber(#2024-01-15#)", CStr(fnIsoWeekNumber(#1/15/2024#))
    T "fnIsoWeekNumber(#2024-12-31#)", CStr(fnIsoWeekNumber(#12/31/2024#))

    Debug.Print "@DONE"
End Sub

' Помощна: отпечатва име=стойност, хваща грешка.
Sub T(ByVal label As String, ByVal val As String)
    Debug.Print "@ok|" & label & " = " & val
End Sub
