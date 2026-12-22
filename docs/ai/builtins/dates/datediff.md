# DateDiff

> `DateDiff(interval, date1, date2[, firstdayofweek[, firstweekofyear]]) → Long`

The number of `interval` boundaries crossed between two dates.

| | |
|---|---|
| **Returns** | `Long` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_datediff`, `date::diff_interval` |
| **Errors** | **5** for an unknown interval |

Intervals: `yyyy`, `q`, `m`, `y`/`d`, `w`, `ww`, `h`, `n`, `s` — the same
set as [`DateAdd`](dateadd.md).

## Example

```vba
Debug.Print DateDiff("d", DateSerial(2024, 1, 1), DateSerial(2024, 3, 1))
Debug.Print DateDiff("m", DateSerial(2024, 1, 15), DateSerial(2024, 4, 14))
Debug.Print DateDiff("m", DateSerial(2024, 1, 15), DateSerial(2024, 4, 15))
Debug.Print DateDiff("yyyy", DateSerial(2023, 12, 31), DateSerial(2024, 1, 1))
Debug.Print DateDiff("h", DateSerial(2024, 1, 1), DateSerial(2024, 1, 2))

Dim a As Date
a = DateSerial(2024, 1, 1)
Debug.Print DateDiff("n", a, a + TimeSerial(1, 30, 0))
Debug.Print DateDiff("s", a, a + TimeSerial(1, 30, 0))
```

```
60
3
3
1
24
90
5400
```

## Gotchas

- **`"m"` is month, `"n"` is minute** — same trap as `DateAdd`.
- **`"yyyy"` counts year *boundaries* crossed**, not elapsed years.
  `DateDiff("yyyy", 2023-12-31, 2024-01-01)` is **1**, though only one day
  passed. This surprises people and is correct.
- **`"m"` counts month boundaries.** `2024-01-15` to `2024-04-14` is `3`
  (three month starts crossed), not `2` months elapsed.
- **`h`/`n`/`s` truncate toward zero**, they do not round. 90 minutes is
  `1` hour, not `2`. ⚠️ **Fixed in 1.0.1** — it used to round.
- Exact boundaries are preserved: `DateDiff("s", d, DateAdd("n", 5, d))`
  is exactly `300`, not 299. (Float error is compensated.)
- Order matters: `DateDiff(i, a, b)` is positive when `b > a`.

## See also

- [DateAdd](dateadd.md) — the inverse
- [DateSerial](dateserial.md)
