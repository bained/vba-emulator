# CLng

> `CLng(expression) → Long`

Converts to a 32-bit Long using **banker's rounding**.

| | |
|---|---|
| **Returns** | a number |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_clng` |
| **Errors** | **6** (Overflow) outside -2147483648..2147483647; 13 for non-numeric |

## Example

```vba
Debug.Print CLng(2.5)
Debug.Print CLng(-2.5)
Debug.Print CLng(2147483647)
```

```
2
-2
2147483647
```

## Gotchas

- **Banker's rounding**: `CLng(2.5)` is `2`, `CLng(3.5)` is `4`.
- **Prefer `CLng` over `CInt`** for counters and IDs. `CInt` is 16-bit and
  overflows at 32767.
- **Overflow is checked.** `CLng(3000000000#)` raises `Err 6`, like
  Excel. Fixed in 1.0.1 (1.0.0 returned the value unchecked).

## See also

- [CInt](cint.md) — 16-bit
- [CDbl](cdbl.md), [CSng](csng.md)

