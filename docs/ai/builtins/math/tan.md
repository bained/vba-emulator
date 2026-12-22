# Tan

> `Tan(number) → Double`

Tangent of an angle in **radians**.

| | |
|---|---|
| **Returns** | `Double` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_tan` |

## Example

```vba
Const PI As Double = 3.14159265358979
Debug.Print Tan(0)
Debug.Print Tan(PI / 4)
```

```
0
0.9999999999999983
```

## Gotchas

- **Radians, not degrees.**
- `Tan(PI / 4)` is `0.9999999999999983`, not `1`. Floating-point again.
- `Tan` grows without bound near PI/2 and has no overflow guard — you
  get a very large number, not an error.

## See also

- [Sin](sin.md), [Cos](cos.md), [Atn](atn.md)
