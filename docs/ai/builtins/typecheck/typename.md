# TypeName

> `TypeName(varname) → String`

The type name as a string.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical for exact types; see the table for the differences |
| **Emulator** | `src/builtins.rs` — `bi_typename` |
| **Errors** | none |

## Example

```vba
Dim v, n As Long, a(3) As Long
Debug.Print TypeName(v)
Debug.Print TypeName(n)
Debug.Print TypeName(5.5)
Debug.Print TypeName("x")
Debug.Print TypeName(Empty)
Debug.Print TypeName(Null)
Debug.Print TypeName(Nothing)
Debug.Print TypeName(True)
Debug.Print TypeName(#1/1/2024#)
Debug.Print TypeName(a)
```

```
Empty
Long
Double
String
Empty
Null
Nothing
Boolean
Date
Variant()
```

## Gotchas

- **`TypeName(5.5)` is `Double`**, not `Single`. And `TypeName(5)` on an
  *expression* is `Long` here; Excel may say `Integer`.
- ⚠️ **`TypeName(Abs(-5))` is `Double`** — the numeric functions here
  always return floating point, while Excel keeps the argument's type.
  Values compare identically; only the name differs.
- ⚠️ **`TypeName(CSng(1.5))` is `Double`** — no `Single` type exists.
- ⚠️ **`TypeName(a)` for a typed array is `Variant()`**, not `Long()`.
  The array element type is not tracked — see `_FIXED.md`.
- `TypeName(Empty)` is `"Empty"`, and `TypeName(Null)` is `"Null"` — both
  are strings, not the empty string.

## See also

- [VarType](vartype.md) — the numeric code
- [IsObject](isobject.md), [IsArray](isarray.md)
