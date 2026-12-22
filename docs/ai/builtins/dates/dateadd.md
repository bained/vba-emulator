# DateAdd

> `DateAdd(interval, number, date) → Date`

Adds `number` of `interval` to `date`.

| | |
|---|---|
| **Returns** | `Date` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_dateadd`, `date::add_interval` |
| **Errors** | **5** for an unknown interval |

| Interval | Meaning |
|---|---|
| `yyyy` | year |
| `q` | quarter (3 months) |
| `m` | month |
| `y` | day of year (same as `d`) |
| `d` | day |
| `w` | weekday (same as `d`) |
| `ww` | week |
| `h` | hour |
| `n` | **minute** (m is month!) |
| `s` | second |

## Example

```vba
Dim d As Date
d = DateSerial(2024, 3, 15)
Debug.Print Format(DateAdd("d", 10, d), "yyyy-mm-dd")
Debug.Print Format(DateAdd("m", 1, DateSerial(2024, 1, 31)), "yyyy-mm-dd")
Debug.Print Format(DateAdd("yyyy", 1, d), "yyyy-mm-dd")
Debug.Print Format(DateAdd("h", 5, d), "yyyy-mm-dd hh:nn")
Debug.Print Format(DateAdd("n", 90, d), "yyyy-mm-dd hh:nn")
```

```
2024-03-25
2024-02-29
2025-03-15
2024-03-15 05:00
2024-03-15 01:30
```

## Gotchas

- **`"m"` is month, `"n"` is minute.** This is the single most common VBA
  date bug. `DateAdd("m", 5, d)` adds five **months**, not five minutes.
- **Month arithmetic clamps to the end of the month.** Adding a month to
  `2024-01-31` gives `2024-02-29` (not `2024-03-02`). This is Excel's
  behaviour and it is reproduced here.
- Interval letters are **case-insensitive**.
- Negative `number` subtracts.
- `"yyyy"` on 29 February clamps to 28 February in a non-leap year.
- ⚠️ **Fixed in 1.0.1**: an unknown interval raised `Err 1` instead of
  `Err 5`. See `_FIXED.md` BUG 29.

## See also

- [DateDiff](datediff.md) — the difference between two dates
- [DateSerial](dateserial.md)
