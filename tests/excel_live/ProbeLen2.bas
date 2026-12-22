Option Explicit

' Probe #16: Len() — САМО валидни случаи (String и Variant).
' Изхвърляме Len(42) — той е compile error.

Public Function RunProbe() As String
    Dim Buf As String
    Dim sv As String
    Dim v As Variant

    Buf = ""

    sv = "ABCDE"
    Buf = Buf & "@a|Len_string_var=" & CStr(Len(sv)) & vbLf
    Buf = Buf & "@a|Len_string_lit=" & CStr(Len("ABCDE")) & vbLf

    v = "ABCDE"
    Buf = Buf & "@a|Len_variant_str=" & CStr(Len(v)) & vbLf

    v = 42
    Buf = Buf & "@a|Len_variant_int=" & CStr(Len(v)) & vbLf

    v = True
    Buf = Buf & "@a|Len_variant_bool=" & CStr(Len(v)) & vbLf

    Buf = Buf & "@DONE" & vbLf
    RunProbe = Buf
End Function
