' ==========================================================
' Example: full OOP with a .cls class - a driver you paste into
' Excel VBA (together with the class module) and it works.
'
' Shows: Set obj = New clsCounter, obj.Method, obj.Prop = v,
' Property Get, a sibling call to a Private function, Class_Initialize.
' ==========================================================

Sub Main()
    Dim c As Object
    Set c = New clsCounter

    Debug.Print "After New: " & c.Count        ' 0 (no Class_Initialize)

    c.Increment
    c.Increment
    c.Increment
    Debug.Print "After 3x Increment: " & c.Count

    c.Count = 100
    Debug.Print "After Count = 100: " & c.Count

    ' Private DoubleValue(mCount) is called inside Report()
    Debug.Print c.Report()

    ' Two independent instances
    Dim d As Object
    Set d = New clsCounter
    Debug.Print "New instance: " & d.Count
    Debug.Print "Old instance: " & c.Count

    ' Set x = Nothing
    Set c = Nothing
    Debug.Print "After Set c = Nothing, TypeName: " & TypeName(c)
End Sub
