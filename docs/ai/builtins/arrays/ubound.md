# UBound

> `UBound(arrayname[, dimension]) → Long`

The highest index of an array.

| | |
|---|---|
| **Returns** | `Long`; `-1` for an empty array |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_ubound` |
| **Errors** | **13** if the argument is not an array; **9** if the dimension does not exist |

## Example

```vba
Dim a
a = Array(1, 2, 3)
Debug.Print UBound(a)

Dim d(3) As Long
Debug.Print UBound(d)

Dim m(1 To 2, 1 To 3) As Long
Debug.Print UBound(m, 1)
Debug.Print UBound(m, 2)
```

```
2
3
2
3
```

## Gotchas

- **`UBound` is the last index, not the count.** `Array(1,2,3)` has
  `UBound = 2`, and the count is `UBound - LBound + 1 = 3`.
- **`UBound(Array())` is `-1`** — an empty array. Loop guards should be
  `For i = LBound(a) To UBound(a)` (which skips the body when empty) or
  `If UBound(a) >= LBound(a) Then`.
- **`dimension` defaults to 1** and is 1-based. `UBound(m)` is the first
  dimension.
- **Asking for a missing dimension raises `Err 9`** (Subscript out of
  range). ⚠️ **Fixed in 1.0.1**: it used to raise `Err 1`.
- **`UBound` on a non-array raises `Err 13`.** ⚠️ Also fixed in 1.0.1.
- **Correct loop idiom:**
  ```vba
  Dim i As Long
  For i = LBound(a) To UBound(a)
      Debug.Print a(i)
  Next i
  ```
  With `For i = 0 To UBound(a)` you get the wrong answer for a 1-based
  array.

## See also

- [LBound](lbound.md)
- [Array](array.md)
- [IsArray](../typecheck/isarray.md) — test before calling
