Option Explicit

' ==========================================================
' Example: pure algorithmic VBA that the emulator runs.
' You can paste this straight into a real VBA editor and it works.
' ==========================================================

Sub Main()
    Dim i As Long
    Dim sum As Long
    sum = 0
    For i = 1 To 10
        sum = sum + i
    Next i
    Debug.Print "Sum 1..10 = "; sum

    Debug.Print "Fizz(15): "; FizzBuzz(15)
    Debug.Print "Fizz(5): "; FizzBuzz(5)
    Debug.Print "Fizz(7): "; FizzBuzz(7)

    Debug.Print "Factorial(6) = "; Factorial(6)

    ' Int and Fix disagree on negatives
    Debug.Print "Int(-3.7) = "; Int(-3.7)
    Debug.Print "Fix(-3.7) = "; Fix(-3.7)

    ' CInt uses banker's rounding (round-half-to-even)
    Debug.Print "CInt(2.5) = "; CInt(2.5)
    Debug.Print "CInt(3.5) = "; CInt(3.5)
End Sub

Function Factorial(n As Long) As Long
    If n <= 1 Then
        Factorial = 1
    Else
        Factorial = n * Factorial(n - 1)
    End If
End Function

Function FizzBuzz(n As Long) As String
    If n Mod 15 = 0 Then
        FizzBuzz = "FizzBuzz"
    ElseIf n Mod 3 = 0 Then
        FizzBuzz = "Fizz"
    ElseIf n Mod 5 = 0 Then
        FizzBuzz = "Buzz"
    Else
        FizzBuzz = CStr(n)
    End If
End Function
