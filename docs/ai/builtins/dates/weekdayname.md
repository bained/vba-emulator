# WeekdayName

> `WeekdayName(weekday[, abbreviate[, firstdayofweek]]) → String`

The name of a weekday.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_weekdayname` |
| **Errors** | **5** if `weekday` is outside 1..7 |

## Example

```vba
Debug.Print WeekdayName(1)
Debug.Print WeekdayName(6)
Debug.Print WeekdayName(1, True)
Debug.Print WeekdayName(1, False, vbMonday)
Debug.Print WeekdayName(7, False, vbMonday)
```

```
Sunday
Friday
Sun
Monday
Sunday
```

## Gotchas

- **`weekday` must be 1..7** (given the `firstdayofweek` in effect).
  Anything else raises `Err 5`, like Excel. ⚠️ **Fixed in 1.0.1**: out of
  range used to return a silent `Saturday`/`Sunday`. See `_FIXED.md`.
- **`firstdayofweek` rotates the numbering.** `WeekdayName(1, False,
  vbMonday)` is `"Monday"`, not `"Sunday"`. ⚠️ **Fixed in 1.0.1**: the
  third argument was ignored. See `_FIXED.md`.
- `WeekdayName` is a **lookup**, not a conversion — pair it with
  [`Weekday`](weekday.md), passing the **same** `firstdayofweek`:
  `WeekdayName(Weekday(d, vbMonday), False, vbMonday)`.
- `abbreviate = True` gives three letters (`Sun`, `Mon`, …, `Sat`).

## See also

- [Weekday](weekday.md) — the number
- [MonthName](monthname.md) — the month equivalent

