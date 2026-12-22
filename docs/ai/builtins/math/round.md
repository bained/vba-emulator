# Round

> `Round(number[, numdecimalplaces]) → number`

Rounds to the given number of decimal places using **banker's rounding**
(round-half-to-even), exactly like Excel.

| | |
|---|---|
| **Returns** | a number |
| **Excel** | identical (both use banker's rounding) |
| **Emulator** | `src/builtins.rs` — `bi_round` |
| **Errors** | 13 for a non-numeric argument |

## Example

```vba
Debug.Print Round(2.5)
Debug.Print Round(3.5)
Debug.Print Round(2.4)
Debug.Print Round(-2.5)
Debug.Print Round(2.675, 2)
Debug.Print Round(2.6, 0)
```

```
2
4
2
-2
2.68
3
```

## Gotchas

- **Banker's rounding**: a .5 goes to the *even* neighbour. `Round(2.5)`
  is `2`, `Round(3.5)` is `4`. If you expect 3 and 4, you want
  `Int(x + 0.5)`, not `Round`.
- `Round` takes an **optional second argument** (decimal places). The
  one-argument form rounds to a whole number.
- `CLng(2.5)` and `CInt(2.5)` are also `2` — same rule. This is not a
  coincidence: VBA uses banker's rounding for all of them.
- `Round(2.675, 2)` is `2.68` (the binary representation of 2.675 is
  slightly above the true value). Not a bug — the same happens in Excel.

## See also

- [Int](int.md) — always rounds down
- [Fix](fix.md) — truncates
- [CInt](cint.md), [CLng](clng.md) — convert with the same rounding
