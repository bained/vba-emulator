# Fix

> `Fix(number) → number`

Truncates toward zero — drops the fractional part regardless of sign.

| | |
|---|---|
| **Returns** | a number, `TypeName(Fix(3.7))` is `Double` here |
| **Excel** | identical values |
| **Emulator** | `src/builtins.rs` — `bi_fix` |
| **Errors** | 13 for a non-numeric argument |

## Example

```vba
Debug.Print Fix(3.7)
Debug.Print Fix(-3.7)
Debug.Print Fix(3)
Debug.Print Fix(-0.5)
```

```
3
-3
3
0
```

## Gotchas

- **`Fix` is not `Int`.** `Fix(-3.7)` is `-3`; [`Int`](int.md)(-3.7) is `-4`.
  They differ for **every** negative non-integer. If you are writing
  financial code that rounds negatives, this is the line that matters.
- `Fix(-0.5)` is `0` (truncation), while `Int(-0.5)` is `-1` (floor).

## See also

- [Int](int.md) — floor
- [Round](round.md) — banker's rounding to N places
