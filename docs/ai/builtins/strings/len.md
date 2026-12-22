# Len

> `Len(string | variable) → Long`

Length of a string in **characters**. For a variable of another type,
returns the number of bytes the type occupies.

| | |
|---|---|
| **Returns** | `Long`; `Null` if the argument is `Null` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_len` |
| **Errors** | none |

## Example

```vba
Debug.Print Len("Hello")
Debug.Print Len("")
Debug.Print Len(Empty)
Debug.Print IsNull(Len(Null))
```

```
5
0
0
True
```

## Gotchas

- Counts **characters**, not bytes. `Len(ChrW(1046))` is `1`, though the
  UTF-8 encoding is 2 bytes.
- **`Len(Null)` returns `Null`**, not `0` and not an error. This is why
  `If Len(x) = 0 Then` is unsafe when `x` can be `Null` — test
  `IsNull(x)` first, or use `Len(x & "")`.
- `Len(Empty)` is `0`.
- ⚠️ **Known difference from Excel:** for **numeric** arguments Excel
  returns the *storage size* (`Len(CLng(1))` = 4, `Len(CDbl(1))` = 8,
  `Len(Now)` = 8). The emulator returns the *digit count* of the printed
  value (`Len(CLng(1))` = 1). This only matters when `Len` is applied to
  a non-string; `Len` on a string — the common case — is correct.
  Workaround: `Len(CStr(x))` if you want the character count
  explicitly, which makes the intent clear and works in both.

## See also

- [IsNull](../typecheck/isnull.md) — test before `Len`
- [Left](left.md), [Mid](mid.md), [Right](right.md)

