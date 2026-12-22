# Type-check functions — all of them

| Function | Signature | Short |
|---|---|---|
| [IIf](iif.md) | `IIf(cond, a, b)` | ternary — **evaluates both** |
| [IsArray](isarray.md) | `IsArray(x)` | is it an array |
| [IsDate](isdate.md) | `IsDate(x)` | can it be a date |
| [IsEmpty](isempty.md) | `IsEmpty(x)` | is it Empty |
| [IsError](iserror.md) | `IsError(x)` | is it an error value — always False here |
| [IsMissing](ismissing.md) | `IsMissing(x)` | was an Optional skipped |
| [IsNull](isnull.md) | `IsNull(x)` | is it Null |
| [IsNumeric](isnumeric.md) | `IsNumeric(x)` | can it be a number |
| [IsObject](isobject.md) | `IsObject(x)` | is it an object reference |
| [TypeName](typename.md) | `TypeName(x)` | type as a string |
| [VarType](vartype.md) | `VarType(x)` | type as a number |

## The traps, in one place

```
IIf(True, 1, 1/0)         -> Err 11    BOTH branches are evaluated
IIf(x<>0, 1/x, 0)         -> Err 11    does not guard; use If
IsObject(Nothing)         -> True      a Nothing is still an object
IsObject(unset Object)    -> True      Dim o As Object starts as Nothing
IsNumeric(True)           -> True      Boolean converts to -1
IsNumeric("")             -> False
IsNumeric(Null)           -> False     but IsNumeric(Empty) is True
IsDate(5)                 -> False     a number is not a recognisable date
IsNull(Empty)             -> False     different states!
Null = Null               -> Null      never True — use IsNull
IsMissing on a non-Optional -> meaningless
```

## `Empty`, `Null`, `Nothing` — three different things

| Value | `IsEmpty` | `IsNull` | `IsObject` | `TypeName` | `VarType` |
|---|---|---|---|---|---|
| `Empty` | **True** | False | False | `Empty` | 0 |
| `Null` | False | **True** | False | `Null` | 1 |
| `Nothing` | False | False | **True** | `Nothing` | 9 |
| `""` | False | False | False | `String` | 8 |
| `0` | False | False | False | `Long` | 3 |

## Common idioms

```vba
' Declare a Variant if it may be Empty
Dim v
If IsEmpty(v) Then v = 0

' Never compare with Null
If IsNull(x) Then ...        ' correct
If x = Null Then ...         ' WRONG — always Null

' Test an array before indexing
If IsArray(a) Then
    If UBound(a) >= 0 Then ...
End If

' Guard an object
If Not o Is Nothing Then o.Close

' Default an optional argument (better than IsMissing)
Sub P(Optional x = 0)
```

## Differences from Excel

| Function | Difference |
|---|---|
| `VarType` on a typed array | always `8204`; Excel gives `8192 + element` |
| `TypeName` on a typed array | `Variant()`; Excel gives `Long()` etc. |
| `VarType`/`TypeName` of `CSng` | `Double`/`5`; Excel gives `Single`/`4` |
| `IsError` | always `False` — no error values exist |
| `IsMissing(Empty)` | `True`; Excel distinguishes "passed Empty" from "skipped" |

Everything else matches, including `IsObject(Nothing)` (fixed in 1.0.1)
and `LBound`/`UBound` on a non-array (now `Err 13`).
