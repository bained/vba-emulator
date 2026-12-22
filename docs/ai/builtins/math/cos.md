# Cos

> `Cos(number) → Double`

Cosine of an angle in **radians**.

| | |
|---|---|
| **Returns** | `Double` in the range -1..1 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cos` |

## Example

```vba
Const PI As Double = 3.14159265358979
Debug.Print Cos(0)
Debug.Print Cos(PI)
Debug.Print Cos(PI / 2)
```

```
1
-1
0.0000000000000016155445744325867
```

## Gotchas

- **Radians, not degrees.** `rad = deg * PI / 180`.
- `Cos(PI / 2)` is **not** exactly `0` — it is about `1.6e-15`. Never
  compare trig results with `= 0`.
- `Cos` is `Sin(x + PI/2)`, so the two share the same floating-point
  caveats.

## See also

- [Sin](sin.md), [Tan](tan.md), [Atn](atn.md)
