# Int

> `Int(number) → number`

Rounds **down** to the nearest integer (mathematical floor). For
negatives this is away from zero: `Int(-3.7)` is `-4`.

| | |
|---|---|
| **Returns** | a number, `TypeName(Int(3.7))` is `Double` here |
| **Excel** | identical values |
| **Emulator** | `src/builtins.rs` — `bi_int` |
| **Errors** | 13 for a non-numeric argument |

## Example

```vba
Debug.Print Int(3.7)
Debug.Print Int(-3.7)
Debug.Print Int(3)
Debug.Print Int(-0.5)
```

```
3
-4
3
-1
```

## Gotchas

- **`Int` is not `Fix`.** `Int(-3.7)` is `-4`; [`Fix`](fix.md)(-3.7) is `-3`.
  `Int` floors, `Fix` truncates toward zero. They agree only for
  non-negative numbers.
- `Int` is **not** a rounding function. To round to nearest use
  [`Round`](round.md) or `CLng`.
- `Int(-0.5)` is `-1`, not `0`.

## See also

- [Fix](fix.md) — truncate toward zero
- [Round](round.md) — banker's rounding to N places
- [CInt](cint.md) — convert with rounding
