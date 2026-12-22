Option Explicit

' L11: Len() с число ЛИТЕРАЛ — compile error в Excel (измерено).

Sub BadLen()
    Dim sv As String
    Dim v As Variant
    sv = "ABCDE"
    v = 42

    ' ❌ L11: Len с числов литерал
    Debug.Print Len(42)
    Debug.Print Len(3.14)

    ' ✅ Len с низ — валидно
    Debug.Print Len("ABCDE")
    Debug.Print Len(sv)

    ' ✅ Len с Variant — валидно (измерено: 5/2/4)
    Debug.Print Len(v)
End Sub
