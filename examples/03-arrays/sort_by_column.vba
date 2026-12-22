Option Explicit

' ============================================================================
' Sorting a 2D array by the n-th column (quick sort, recursion)
'
' Shows:
'   * recursion used for real
'   * a function that RETURNS A NEW array (instead of mutating ByRef)
'   * working with 2D arrays (Variant)
'   * `ReDim`, `UBound`/`LBound` with a dimension
'   * `Split` / arrays of strings
'
' IMPORTANT - why it returns a new array:
'   The old `qsortJaggedArr.cls` from the real project did
'   `Sub sortJaggedArr(ByRef sArr, col)` and inside `sArr = tmpArr`.
'   In this emulator `ByRef` works for MUTATING elements (`arr(i) = x`),
'   but not for reassigning the whole variable.
'   Hence here: `arr = SortByColumn(arr, 2)` - clear and safe.
'
' Usage:
'   Dim a As Variant
'   ReDim a(1 To 3, 1 To 2)
'   a(1, 1) = "Charlie" : a(1, 2) = 30
'   a(2, 1) = "Alice"   : a(2, 2) = 10
'   a(3, 1) = "Bob"     : a(3, 2) = 20
'   a = SortByColumn(a, 2)     ' sort by the second column
'   ' -> Alice, Bob, Charlie
' ============================================================================

''' Returns a NEW 2D array, sorted by `col` (1-based).
'''
''' Algorithm: quick sort with recursion (as in `qsortJaggedArr.cls`), but
''' instead of mutating the input array it returns a new one.
Function SortByColumn(ByVal arr As Variant, ByVal col As Long) As Variant
    Dim n As Long
    Dim lb As Long
    Dim ub As Long
    Dim tmp As Variant
    Dim i As Long, j As Long

    ' Copy the input so the original is untouched.
    lb = LBound(arr, 1)
    ub = UBound(arr, 1)
    ReDim tmp(lb To ub, LBound(arr, 2) To UBound(arr, 2))
    For i = lb To ub
        For j = LBound(arr, 2) To UBound(arr, 2)
            tmp(i, j) = arr(i, j)
        Next j
    Next i

    ' Quick sort of the rows by column `col`.
    Call QuickSortRows(tmp, col, lb, ub)

    SortByColumn = tmp
End Function

''' Quick sort over the rows of a 2D array, comparing the `col`-th cell.
Private Sub QuickSortRows(ByRef a As Variant, ByVal col As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long
    Dim pivot As Variant
    Dim tmpRow As Variant
    Dim k As Long

    If lo >= hi Then Exit Sub

    i = lo
    j = hi
    pivot = a((lo + hi) \ 2, col)

    Do
        Do While a(i, col) < pivot
            i = i + 1
        Loop
        Do While a(j, col) > pivot
            j = j - 1
        Loop
        If i <= j Then
            ' Swap the WHOLE rows i and j.
            ReDim tmpRow(LBound(a, 2) To UBound(a, 2))
            For k = LBound(a, 2) To UBound(a, 2)
                tmpRow(k) = a(i, k)
            Next k
            For k = LBound(a, 2) To UBound(a, 2)
                a(i, k) = a(j, k)
            Next k
            For k = LBound(a, 2) To UBound(a, 2)
                a(j, k) = tmpRow(k)
            Next k
            i = i + 1
            j = j - 1
        End If
    Loop Until i > j

    ' Recurse into both halves.
    If lo < j Then Call QuickSortRows(a, col, lo, j)
    If i < hi Then Call QuickSortRows(a, col, i, hi)
End Sub

' ---------------------------------------------------------------------------
' Demonstration
' ---------------------------------------------------------------------------

Sub Main()
    Dim a As Variant
    Dim i As Long

    ' Data: name + age + city
    ReDim a(1 To 5, 1 To 3)
    a(1, 1) = "Charlie" : a(1, 2) = 30 : a(1, 3) = "Sofia"
    a(2, 1) = "Alice"   : a(2, 2) = 25 : a(2, 3) = "Plovdiv"
    a(3, 1) = "Eve"     : a(3, 2) = 35 : a(3, 3) = "Varna"
    a(4, 1) = "Bob"     : a(4, 2) = 22 : a(4, 3) = "Burgas"
    a(5, 1) = "Dave"    : a(5, 2) = 28 : a(5, 3) = "Ruse"

    Debug.Print "@orig"
    For i = 1 To 5
        Debug.Print "  " & a(i, 1) & " (" & CStr(a(i, 2)) & ", " & a(i, 3) & ")"
    Next i

    ' Sort by name (column 1)
    Dim byName As Variant
    byName = SortByColumn(a, 1)
    Debug.Print "@by_name"
    For i = 1 To 5
        Debug.Print "  " & byName(i, 1)
    Next i

    ' Sort by age (column 2)
    Dim byAge As Variant
    byAge = SortByColumn(a, 2)
    Debug.Print "@by_age"
    For i = 1 To 5
        Debug.Print "  " & byAge(i, 1) & " = " & CStr(byAge(i, 2))
    Next i

    ' Sort by city (column 3)
    Dim byCity As Variant
    byCity = SortByColumn(a, 3)
    Debug.Print "@by_city"
    For i = 1 To 5
        Debug.Print "  " & byCity(i, 3) & " (" & byCity(i, 1) & ")"
    Next i

    ' The original is unchanged.
    Debug.Print "@orig_unchanged"
    For i = 1 To 5
        Debug.Print "  " & a(i, 1)
    Next i

    Debug.Print "@DONE"
End Sub
