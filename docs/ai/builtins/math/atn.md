# Atn

> `Atn(number) → Double`

Arctangent, in **radians**, in the range -PI/2..PI/2.

| | |
|---|---|
| **Returns** | `Double` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_atn` |

## Example

```vba
Debug.Print Atn(0)
Debug.Print Atn(1)
Debug.Print Atn(1) * 4
```

```
0
0.7853981633974483
3.141592653589793
```

## Gotchas

- **`Atn(1) * 4` is the idiomatic way to get PI in VBA.** There is no
  `PI` constant built in. `Const PI = 4 * Atn(1)` or, as a literal,
  `3.14159265358979`.
- There is **no `Asin` and no `Acos`**. Derive them:
  - `Asin(x) = Atn(x / Sqr(1 - x * x))`
  - `Acos(x) = Atn(-x / Sqr(1 - x * x)) + 2 * Atn(1)`
- `Atn` takes one argument only; there is no two-argument `Atn2`.

## See also

- [Sin](sin.md), [Cos](cos.md), [Tan](tan.md)
