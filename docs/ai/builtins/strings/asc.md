# Asc

> `Asc(string) → Long`

The **character code** of the first character.

| | |
|---|---|
| **Returns** | `Long` |
| **Excel** | identical for 0..127 |
| **Emulator** | `src/builtins.rs` — `bi_asc` |
| **Errors** | **5** if the string is empty |

## Example

```vba
Debug.Print Asc("A")
Debug.Print Asc("AB")
Debug.Print Asc(Chr(65))
```

```
65
65
65
```

## Gotchas

- Only the **first character** is used. `Asc("AB")` is `65`.
- **`Asc("")` raises `Err 5`**, matching Excel. It used to return `0`.
  See `_FIXED.md` BUG 17.
- For ASCII (0..127) this matches Excel exactly. For characters above
  127, Excel returns the code in the current ANSI code page while the
  emulator returns the Unicode code point — use `AscW` if you want the
  Unicode value explicitly.
- Common: `Asc(Chr(13))` is `13`, `Asc(vbTab)` is `9`.

## See also

- [Chr](chr.md) — the inverse
- [AscW](ascw.md) — Unicode version
