# Sgn

> `Sgn(number) → Integer`

Returns `-1`, `0` or `1` depending on the sign.

| | |
|---|---|
| **Returns** | `-1`, `0` or `1` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_sgn` |
| **Errors** | 13 for a non-numeric argument |

## Example

```vba
Debug.Print Sgn(-2)
Debug.Print Sgn(0)
Debug.Print Sgn(3.5)
```

```
-1
0
1
```

## Gotchas

- `Sgn(-0.0001)` is `-1` — it tests the sign, not the magnitude.
- `Sgn(Empty)` is `0`, so [IsEmpty](../../builtins/typecheck/isempty.md)
  remains the way to distinguish "not set" from "zero".
- Common use: `If Sgn(a - b) = Sgn(c - d)` compares directions.

## See also

- [Abs](abs.md) — magnitude without the sign
