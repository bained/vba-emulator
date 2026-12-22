Option Explicit

' ==========================================================
' Example: 2D arrays (matrices) - valid VBA, runs in Excel too.
' Shows Dim a(1 To n, 1 To m), a(i, j), LBound/UBound(a, dim),
' ReDim Preserve (last dimension only) and matrix multiplication.
' ==========================================================

Sub Main()
    Dim A(1 To 2, 1 To 3) As Long
    Dim B(1 To 3, 1 To 2) As Long
    Dim i As Long
    Dim j As Long

    ' A = [1 2 3; 4 5 6]
    For i = 1 To 2
        For j = 1 To 3
            A(i, j) = (i - 1) * 3 + j
        Next j
    Next i

    ' B = [1 2; 3 4; 5 6]
    For i = 1 To 3
        For j = 1 To 2
            B(i, j) = (i - 1) * 2 + j
        Next j
    Next i

    Debug.Print "Dimensions of A: " & UBound(A, 1) & "x" & UBound(A, 2)
    Debug.Print "A(2, 3) = " & A(2, 3)

    Dim C() As Long
    ReDim C(1 To UBound(A, 1), 1 To UBound(B, 2))
    Call Multiply(A, B, C)
    PrintMatrix "A*B", C

    ' ReDim Preserve on the last dimension (the only one VBA allows)
    ReDim Preserve C(1 To UBound(C, 1), 1 To 3)
    C(1, 3) = 999
    Debug.Print "After Preserve UBound(C, 2) = " & UBound(C, 2)
    Debug.Print "C(1, 3) = " & C(1, 3)
End Sub

Sub Multiply(ByRef A, ByRef B, ByRef C)
    Dim i As Long
    Dim j As Long
    Dim k As Long
    For i = LBound(A, 1) To UBound(A, 1)
        For j = LBound(B, 2) To UBound(B, 2)
            C(i, j) = 0
            For k = LBound(A, 2) To UBound(A, 2)
                C(i, j) = C(i, j) + A(i, k) * B(k, j)
            Next k
        Next j
    Next i
End Sub

Sub PrintMatrix(label As String, M)
    Dim i As Long
    Dim j As Long
    Dim row As String
    For i = LBound(M, 1) To UBound(M, 1)
        row = ""
        For j = LBound(M, 2) To UBound(M, 2)
            If Len(row) > 0 Then row = row & ", "
            row = row & M(i, j)
        Next j
        Debug.Print label & "(" & i & ") = [" & row & "]"
    Next i
End Sub
