Option Explicit

' ============================================================================
' Реален тест: qsortJaggedArr.cls — quick sort с рекурсия.
'
' Тества:
'   * рекурсия (QuickSortIndices вика себе си)
'   * 2D масив + ReDim
'   * ByRef (sortJaggedArr ПРОМЕНЯ входния масив)
'   * Variant масиви
'
' ВАЖНО: класът се зарежда като `.cls` (VERSION 1.0 CLASS), затова
' създаваме инстанция с `New qsortJaggedArr`.
' ============================================================================

Sub Main()
    Debug.Print "@start"

    ' --- Т1: прост 1-column масив ---
    Dim arr1 As Variant
    ReDim arr1(1 To 5, 1 To 1)
    arr1(1, 1) = 50
    arr1(2, 1) = 10
    arr1(3, 1) = 40
    arr1(4, 1) = 20
    arr1(5, 1) = 30

    Dim s1 As qsortJaggedArr
    Set s1 = New qsortJaggedArr

    Call s1.sortJaggedArr(arr1, 1)

    Debug.Print "@t1|[" & CStr(arr1(1, 1)) & "," & CStr(arr1(2, 1)) & "," & CStr(arr1(3, 1)) & "," & CStr(arr1(4, 1)) & "," & CStr(arr1(5, 1)) & "]"

    ' --- Т2: 2D масив, сортиране по 2-ра колона ---
    Dim arr2 As Variant
    ReDim arr2(1 To 3, 1 To 2)
    ' Ред 1: id=30, key=3
    arr2(1, 1) = 30
    arr2(1, 2) = 3
    ' Ред 2: id=10, key=1
    arr2(2, 1) = 10
    arr2(2, 2) = 1
    ' Ред 3: id=20, key=2
    arr2(3, 1) = 20
    arr2(3, 2) = 2

    Dim s2 As qsortJaggedArr
    Set s2 = New qsortJaggedArr
    Call s2.sortJaggedArr(arr2, 2)

    ' Очакваме: подредени по key (1,2,3) → id (10,20,30)
    Debug.Print "@t2|[" & CStr(arr2(1, 1)) & "," & CStr(arr2(2, 1)) & "," & CStr(arr2(3, 1)) & "]"

    ' --- Т3: вече сортиран масив (best case) ---
    Dim arr3 As Variant
    ReDim arr3(1 To 3, 1 To 1)
    arr3(1, 1) = 1
    arr3(2, 1) = 2
    arr3(3, 1) = 3

    Dim s3 As qsortJaggedArr
    Set s3 = New qsortJaggedArr
    Call s3.sortJaggedArr(arr3, 1)
    Debug.Print "@t3|[" & CStr(arr3(1, 1)) & "," & CStr(arr3(2, 1)) & "," & CStr(arr3(3, 1)) & "]"

    ' --- Т4: обърнат масив (worst case) ---
    Dim arr4 As Variant
    ReDim arr4(1 To 4, 1 To 1)
    arr4(1, 1) = 4
    arr4(2, 1) = 3
    arr4(3, 1) = 2
    arr4(4, 1) = 1

    Dim s4 As qsortJaggedArr
    Set s4 = New qsortJaggedArr
    Call s4.sortJaggedArr(arr4, 1)
    Debug.Print "@t4|[" & CStr(arr4(1, 1)) & "," & CStr(arr4(2, 1)) & "," & CStr(arr4(3, 1)) & "," & CStr(arr4(4, 1)) & "]"

    ' --- Т5: един елемент ---
    Dim arr5 As Variant
    ReDim arr5(1 To 1, 1 To 1)
    arr5(1, 1) = 99

    Dim s5 As qsortJaggedArr
    Set s5 = New qsortJaggedArr
    Call s5.sortJaggedArr(arr5, 1)
    Debug.Print "@t5|[" & CStr(arr5(1, 1)) & "]"

    Debug.Print "@DONE"
End Sub
