# Sin

> `Sin(number) → Double`

Sine of an angle in **radians**.

| | |
|---|---|
| **Returns** | `Double` in the range -1..1 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_sin` |

## Example

```vba
Const PI As Double = 3.14159265358979
Debug.Print Sin(0)
Debug.Print Sin(PI / 2)
Debug.Print Sin(PI)
```

```
0
1
0.0000000000000032310891488651735
```

## Gotchas

- **Radians, not degrees.** VBA has no built-in `Radians`, so:
  `rad = deg * PI / 180` where `PI = 4 * Atn(1)`.
- `Sin(PI)` is **not** exactly `0` — it is about `3.2e-15`. Floating-point
  sine of an approximation of pi is never exactly zero. Round it, or
  compare against an epsilon.
- ⚠️ `Atn` is the only inverse trig function that exists. No `Asin`,
  no `Acos` — derive them: `Asin(x) = Atn(x / Sqr(1 - x * x))`.

## See also

- [Cos](cos.md), [Tan](tan.md), [Atn](atn.md)
