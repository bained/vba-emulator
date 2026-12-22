# ChrW

> `ChrW(charcode) → String`

The Unicode character with the given code point.

| | |
|---|---|
| **Returns** | `String` (one character) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_chrw` |
| **Errors** | 5 for an invalid code point |

## Example

```vba
Debug.Print ChrW(1046)
Debug.Print Len(ChrW(1046))
Debug.Print AscW(ChrW(1046))
```

```
Ж
1
1046
```

## Gotchas

- **`ChrW` handles the full Unicode range**, unlike [`Chr`](chr.md) which
  is limited to 0..255.
- Cyrillic, Greek, CJK all work: `ChrW(1046)` is `Ж`, `ChrW(945)` is `α`.
- Counts as **one character**: `Len(ChrW(1046))` is `1`, though the UTF-8
  encoding takes 2 bytes.
- Round-trips with [`AscW`](ascw.md).

## See also

- [AscW](ascw.md) — the inverse
- [Chr](chr.md) — ANSI, 0..255
