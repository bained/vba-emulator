# Chr

> `Chr(charcode) → String`

The character with the given **ANSI** code.

| | |
|---|---|
| **Returns** | `String` (one character) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_chr` |
| **Errors** | **5** if `charcode` is outside 0..255 |

## Example

```vba
Debug.Print Chr(65)
Debug.Print Len(Chr(0))
Debug.Print Asc(Chr(65))
```

```
A
1
65
```

## Gotchas

- **Range is 0..255.** `Chr(300)` raises `Err 5`, matching Excel. For
  Unicode beyond 255 use [`ChrW`](chrw.md).
- `Chr(0)` returns a one-character string containing NUL — `Len` is `1`,
  not 0.
- ⚠️ **Fixed in 1.0.1:** `Chr(300)` used to succeed and return the
  Unicode character, because the emulator has no ANSI code page. Now it
  raises `Err 5` like Excel. See `_FIXED.md` BUG 16.
- Common codes: `Chr(9)` tab, `Chr(10)` LF, `Chr(13)` CR,
  `Chr(13) & Chr(10)` CRLF.

## See also

- [ChrW](chrw.md) — Unicode version
- [Asc](asc.md) — the inverse
