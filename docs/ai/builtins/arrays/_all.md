# Array functions — all of them

| Function | Signature | Short |
|---|---|---|
| [Array](array.md) | `Array([args...])` | build a 0-based Variant array |
| [LBound](lbound.md) | `LBound(a[, dim])` | lowest index |
| [UBound](ubound.md) | `UBound(a[, dim])` | highest index |

## Index bases — the source of most array bugs

| How the array was made | `LBound` | `UBound` for n elements |
|---|---|---|
| `Array(1, 2, 3)` | **0** | 2 |
| `Split("a,b,c", ",")` | **0** | 2 |
| `Dim a(3)` | **0** | 3 (four elements!) |
| `ReDim a(1 To 3)` | **1** | 3 |

**Never assume the base.** Write `For i = LBound(a) To UBound(a)`.

## The traps, in one place

```
Dim a(3)            -> indices 0..3, that is FOUR elements, not three
Array(1,2,3)        -> indices 0..2, THREE elements
UBound(Array())     -> -1          an empty array has UBound -1
UBound(a)           -> last index, NOT the count
LBound(a, 2) on 1D  -> Err 9       Subscript out of range
LBound(5)           -> Err 13      Type mismatch
```

## Common idioms

```vba
' Safe loop (works for any base, skips an empty array)
Dim i As Long
For i = LBound(a) To UBound(a)
    Debug.Print a(i)
Next i

' Count of elements
n = UBound(a) - LBound(a) + 1

' Grow an array, keeping the contents
ReDim Preserve a(LBound(a) To UBound(a) + 1)
a(UBound(a)) = newValue

' Last element, whatever the base
last = a(UBound(a))

' Reverse a 1D array into another
Dim r() As Variant
ReDim r(LBound(a) To UBound(a))
For i = LBound(a) To UBound(a)
    r(i) = a(UBound(a) + LBound(a) - i)
Next i
```

## Differences from Excel

| Feature | Difference |
|---|---|
| `Array(...)` into a **typed** variable | emulator accepts silently; Excel raises `Err 13` |
| `VarType` of a typed array | always `8204`; Excel gives `8192 + element` |

Everything else matches, including the error numbers for a bad
dimension (9) and a non-array argument (13).

## Fixed in 1.0.1

- `LBound`/`UBound` on a **non-array**: `Err 1` → **`Err 13`**
- `LBound`/`UBound` with a **missing dimension**: `Err 1` → **`Err 9`**
