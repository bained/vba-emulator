# AscW

> `AscW(string) → Long`

The **Unicode code point** of the first character.

| | |
|---|---|
| **Returns** | `Long` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_ascw` |
| **Errors** | 0 for an empty string |

## Example

```vba
Debug.Print AscW("A")
Debug.Print AscW(ChrW(1046))
Debug.Print AscW(ChrW(945))
```

```
65
1046
945
```

## Gotchas

- Only the **first character** is used.
- Unlike [`Asc`](asc.md), `AscW("")` returns `0` rather than raising an
  error. Excel behaves the same way.
- Returns the **Unicode code point**, not an ANSI byte — so Cyrillic is
  1046, not some code-page value.

## See also

- [ChrW](chrw.md) — the inverse
- [Asc](asc.md) — ANSI version
