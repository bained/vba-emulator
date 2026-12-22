# VarType

> `VarType(varname) → Integer`

The type as a numeric code (`vbLong` = 3, `vbString` = 8, …).

| | |
|---|---|
| **Returns** | `Integer` |
| **Excel** | identical for scalars; differs for typed arrays and `Single` |
| **Emulator** | `src/builtins.rs` — `bi_vartype` |
| **Errors** | none |

## Codes

| Code | Constant | Type |
|---|---|---|
| 0 | `vbEmpty` | Empty |
| 1 | `vbNull` | Null |
| 2 | `vbInteger` | Integer |
| 3 | `vbLong` | Long |
| 4 | `vbSingle` | Single |
| 5 | `vbDouble` | Double |
| 6 | `vbCurrency` | Currency |
| 7 | `vbDate` | Date |
| 8 | `vbString` | String |
| 9 | `vbObject` | Object |
| 11 | `vbBoolean` | Boolean |
| 12 | `vbVariant` | Variant |
| 8192 | `vbArray` | (added to the element code) |

## Example

```vba
Dim v, a
Debug.Print VarType(v)
Debug.Print VarType(Null)
Debug.Print VarType(5)
Debug.Print VarType(5.5)
Debug.Print VarType("x")
Debug.Print VarType(True)
Debug.Print VarType(#1/1/2024#)
Debug.Print VarType(Array(1, 2))
```

```
0
1
3
5
8
11
7
8204
```

## Gotchas

- **Arrays are `8192 + element code`.** `Array(1,2)` is a Variant array:
  `8192 + 12 = 8204`. A `Dim a(3) As Long` in Excel is `8192 + 3 = 8195`.
- ⚠️ **Typed arrays are always `8204` here.** The element type is not
  tracked, so `VarType(Dim a(3) As Long)` is `8204`, not `8195`. Same for
  Integer/String/Double arrays. See `_FIXED.md`.
- ⚠️ **`VarType(CSng(x))` is `5`** (vbDouble), not `4` (vbSingle). No
  `Single` type exists.
- To test an array: `If VarType(x) And vbArray Then …` — the `And 8192`
  check works because the array bit is separate from the element code.

## See also

- [TypeName](typename.md) — the name instead of the code
- [IsArray](isarray.md), [IsObject](isobject.md)
