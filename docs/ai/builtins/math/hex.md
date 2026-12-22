# Hex

> `Hex(number) → String`

Hexadecimal string, uppercase, no `0x` prefix.

| | |
|---|---|
| **Returns** | `String` (`"FF"`, `"0"`, `"10"`) |
| **Excel** | identical for values that fit in 16 bits |
| **Emulator** | `src/builtins.rs` — `bi_hex` |
| **Errors** | 13 for a non-numeric argument |

## Example

```vba
Debug.Print Hex(255)
Debug.Print Hex(0)
Debug.Print Hex(16)
Debug.Print Hex(-1)
```

```
FF
0
10
FFFF
```

## Gotchas

- **Uppercase**, no prefix. `Hex(255)` is `"FF"`, not `"0xFF"` or `"ff"`.
- `Hex(-1)` is `"FFFF"` — Excel treats the literal as a 16-bit Integer
  and renders two's complement.
- ⚠️ **Known limitation:** there is no separate `Integer`/`Long` variant,
  so `Hex(-1&)` also gives `"FFFF"` instead of Excel's `"FFFFFFFF"`.
  Values above 65535 do render as 32 bits (`Hex(70000)` = `"11170"`).
- Round-trips with `Val`: `Val("&H" & Hex(255))` is `255`, and
  `Val("&HFF")` is `255`.

## See also

- [Oct](oct.md)
- [Val](val.md) — parses `&H` prefixes

