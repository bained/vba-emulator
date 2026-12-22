# DateSerial

> `DateSerial(year, month, day[, hour[, minute[, second]]]) → Date`

Builds a date from its parts. **Out-of-range parts wrap**, exactly like
Excel.

| | |
|---|---|
| **Returns** | `Date` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_dateserial` |
| **Errors** | none — out-of-range values wrap |

## Example

```vba
Debug.Print Format(DateSerial(2024, 3, 15), "yyyy-mm-dd")
Debug.Print Format(DateSerial(2024, 13, 1), "yyyy-mm-dd")
Debug.Print Format(DateSerial(2024, 0, 1), "yyyy-mm-dd")
Debug.Print Format(DateSerial(2024, 1, 0), "yyyy-mm-dd")
Debug.Print CDbl(DateSerial(2024, 1, 1, 1, 30))
```

```
2024-03-15
2025-01-01
2023-12-01
2023-12-31
45292.0625
```

## Gotchas

- **Month 13 rolls into the next year**; month 0 into December of the
  previous year. Day 0 is the last day of the previous month. This is a
  feature, not a bug — `DateSerial(y, m + 1, 0)` is the idiomatic
  "last day of month m".
- **`DateSerial(2024, 3, 15)` is a Date, not a string.** `Debug.Print`
  shows it in the date format; use `Format` to control it.
- **4–6 arguments add time.** `DateSerial(2024, 1, 1, 1, 30)` is
  `45292.0625`. ⚠️ **Fixed in 1.0.1**: extra arguments were silently
  ignored, so it returned `45292`. See `_FIXED.md` BUG 24.
- For the current date use [`Date`](date.md), not `DateSerial`.

## See also

- [DateValue](datevalue.md) — parse from a string
- [TimeSerial](timeserial.md) — time only
- [DateAdd](dateadd.md) — add an interval
