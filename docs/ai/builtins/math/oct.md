# Oct

> `Oct(number) → String`

Octal string, uppercase digits, no prefix.

| | |
|---|---|
| **Returns** | `String` (`"10"`, `"0"`, `"777"`) |
| **Excel** | identical for values that fit in 16 bits |
| **Emulator** | `src/builtins.rs` — `bi_oct` |
| **Errors** | 13 for a non-numeric argument |

## Example

```vba
Debug.Print Oct(8)
Debug.Print Oct(0)
Debug.Print Oct(511)
Debug.Print Oct(-1)
```

```
10
0
777
177777
```

## Gotchas

- `Oct(-1)` is `"177777"` — 16-bit two's complement in octal.
- ⚠️ **Known limitation:** same as [Hex](hex.md) — no separate
  `Integer`/`Long` variant, so `Oct(-1&)` also renders as 16 bits.
- Octal **literals** `&O17` now parse (fixed in 1.0.1) and are the
  inverse: `&O17` is `15`, `Oct(15)` is `"17"`.

## See also

- [Hex](hex.md)
- [Val](val.md) — parses `&O` prefixes


## See also

- [Hex](hex.md) — also absent, with the same loop pattern
- [Val](val.md)
