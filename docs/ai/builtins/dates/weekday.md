# Weekday

> `Weekday(date[, firstdayofweek]) → Integer`

Day of the week as a number.

| | |
|---|---|
| **Returns** | `Integer` 1..7 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_weekday` |
| **Errors** | **13** if the argument is not a date |

| `firstdayofweek` | Constants |
|---|---|
| 1 (default) | `vbSunday` → Sunday=1 … Saturday=7 |
| 2 | `vbMonday` → Monday=1 … Sunday=7 |
| 3..7 | `vbTuesday` … `vbSaturday` |

## Example

```vba
Dim d As Date
d = DateSerial(2024, 3, 15)          ' a Friday
Debug.Print Weekday(d)
Debug.Print Weekday(d, vbMonday)
Debug.Print Weekday(d, vbSunday)
```

```
6
5
6
```

## Gotchas

- **The default is Sunday=1**, which is the US convention. In Europe you
  almost always want `vbMonday`, where Monday=1.
- The number depends on `firstdayofweek` — the same date gives different
  numbers. That is the point of the argument, and the source of most
  weekday bugs.
- To get the **name**, use [`WeekdayName`](weekdayname.md).
- 15 March 2024 is a Friday: `6` with Sunday-first, `5` with Monday-first.

## See also

- [WeekdayName](weekdayname.md) — "Friday"
- [Day](day.md) — day of the month (different!)
