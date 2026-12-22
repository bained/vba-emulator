# InStr

> `InStr([start,] string1, string2[, compare]) → Long`

Returns the **1-based** position of `string2` inside `string1`, or `0`.

| | |
|---|---|
| **Returns** | `Long` (1-based position, or 0) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_instr` |
| **Errors** | 5 if `start < 1` |

## Two forms

```vba
InStr(string1, string2 [, compare])         ' 2 or 3 arguments
InStr(start, string1, string2 [, compare])  ' 3 or 4 arguments, start is a number
```

The form is chosen by the **type of the first argument**: a number means
the `start` form.

## Example

```vba
Debug.Print InStr("Hello", "l")
Debug.Print InStr("Hello", "z")
Debug.Print InStr(4, "Hello", "l")
Debug.Print InStr("Hello", "L", vbTextCompare)
Debug.Print InStr(1, "Hello", "L", vbBinaryCompare)
Debug.Print InStr("Hello", "")
```

```
3
0
4
3
0
1
```

## Gotchas

- **1-based**, returns `0` for "not found" (never `-1`).
- `start` is **1-based**: `InStr(4, "Hello", "l")` is `4`.
- The two forms differ in **argument order**: `start` comes first, the
  string second. Easy to confuse with `InStrRev`, where `start` is third.
- `vbTextCompare` (1) matches case-insensitively; `vbBinaryCompare` (0)
  is the default.
- Empty needle returns `1` (the start position), not 0.
- ⚠️ **Fixed in 1.0.1:** `InStr("Hello", "L", vbTextCompare)` used to fail
  with `"argument #1 is not a number"`, because the form was chosen by
  argument **count** instead of type. See `_FIXED.md` BUG 10.

## See also

- [InStrRev](instrrev.md) — search from the end
- [Replace](replace.md) — replace what you find
- [StrComp](strcomp.md) — compare without a position
