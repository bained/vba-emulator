# LBound

> `LBound(arrayname[, dimension]) → Long`

The lowest index of an array.

| | |
|---|---|
| **Returns** | `Long` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_lbound` |
| **Errors** | **13** if the argument is not an array; **9** if the dimension does not exist |

## Example

```vba
Dim a
a = Array(1, 2, 3)
Debug.Print LBound(a)

Dim d(3) As Long
Debug.Print LBound(d)

Dim m(1 To 2, 1 To 3) As Long
Debug.Print LBound(m, 1)
Debug.Print LBound(m, 2)
```

```
0
0
1
1
```

## Gotchas

- **`Array()` is 0-based**, `Dim a(3)` is 0-based, `ReDim a(1 To 5)` is
  1-based. Never assume — always call `LBound`.
- **`LBound` on a 2D array returns the bound of `dimension`, which
  defaults to 1.** `LBound(m)` is dimension 1.
- `dimension` is **1-based**, not 0-based. `LBound(m, 1)` is the first
  dimension.
- **Asking for a dimension that does not exist raises `Err 9`**
  (Subscript out of range) — e.g. `LBound(a_1d, 2)`. ⚠️ **Fixed in
  1.0.1**: it used to raise `Err 1`.
- `LBound` on a **non-array** raises `Err 13`. ⚠️ Also fixed in 1.0.1.

## See also

- [UBound](ubound.md)
- [Array](array.md)
- [IsArray](../typecheck/isarray.md) — test before calling
