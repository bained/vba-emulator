# Mid

> `Mid(string, start[, length]) → String`

Substring starting at **1-based** `start`.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_mid` |
| **Errors** | **5** if `start < 1` or `length < 0` |

## Example

```vba
Debug.Print "[" & Mid("Hello", 2, 3) & "]"
Debug.Print "[" & Mid("Hello", 3) & "]"
Debug.Print "[" & Mid("Hello", 10) & "]"
Debug.Print "[" & Mid("Hello", 2, 0) & "]"
```

```
[ell]
[llo]
[]
[]
```

## Gotchas

- **`start` is 1-based.** `Mid("Hello", 1, 1)` is `"H"`.
- `start` past the end returns `""` — **no error**. This is practical:
  slicing near the end never crashes.
- `length` omitted returns to the end of the string.
- `length = 0` returns `""`.
- ⚠️ **Fixed in 1.0.1:** `Mid("Hello", 0)` used to return `"Hello"`
  (silently treated as 1). Excel raises **Err 5**, and so does the
  emulator now. Same for a negative `start` or negative `length`.
  See `_FIXED.md` BUG 14.

## See also

- [Left](left.md), [Right](right.md) — the two-argument shortcuts
- [Len](len.md) — measure first
- [InStr](instr.md) — find the position
