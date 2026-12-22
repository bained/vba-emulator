# Day

> `Day(date) → Integer`

The day-of-month (1–31) of a date.

| | |
|---|---|
| **Returns** | `Integer` 1..31 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_day` |
| **Errors** | **13** if the argument is not a date |

## Example

```vba
Debug.Print Day(DateSerial(2024, 3, 15))
Debug.Print Day(DateSerial(2024, 2, 29))
Debug.Print Day(0)
```

```
15
29
30
```

## Gotchas

- **Day of the month**, not day of the week. For the weekday use
  [`Weekday`](weekday.md).
- Leap day is a normal date: `Day(DateSerial(2024, 2, 29))` is `29`.
- `Day(0)` is `30` — serial 0 is 1899-12-30.

## See also

- [Year](year.md), [Month](month.md)
- [Weekday](weekday.md) — day of the week
