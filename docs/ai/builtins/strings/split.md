# Split

> `Split(expression[, delimiter[, limit[, compare]]]) → Variant()`

Splits a string into a **0-based** array.

| | |
|---|---|
| **Returns** | `Variant()` array, `LBound = 0` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_split` |
| **Errors** | none |

## Example

```vba
Dim a
a = Split("a,b,c", ",")
Debug.Print LBound(a) & ".." & UBound(a) & " " & Join(a, "|")

a = Split("a,b,c,d", ",", 2)
Debug.Print UBound(a) & " " & Join(a, "|")

a = Split("")
Debug.Print UBound(a) & " [" & a(0) & "]"
```

```
0..2 a|b|c
1 a|b,c,d
0 []
```

## Gotchas

- **0-based**, unlike `Dim a(3)` which is 0..3 but `ReDim a(1 To 5)` which
  is 1-based. `LBound` is `0` here.
- **`limit` counts ELEMENTS, not splits.** `limit = 2` on `"a,b,c,d"`
  gives **two** elements: `"a"` and `"b,c,d"`. This is different from
  most languages' `split` and surprises people.
- **`Split("")` returns an array with ONE empty string**, not an empty
  array. `UBound` is `0`.
- Empty `delimiter` splits into individual characters.
- Default `delimiter` is a single space.
- `vbTextCompare` splits case-insensitively but keeps the original text.
- ⚠️ **Fixed in 1.0.1:** `limit` and `compare` were ignored, and
  `Split("")` returned an empty array. See `_FIXED.md` BUG 11.

## See also

- [Join](join.md) — the inverse
- [Array](../arrays/array.md) — build one from literals
- [LBound](../arrays/lbound.md), [UBound](../arrays/ubound.md)
