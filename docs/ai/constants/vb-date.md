# `vb*` date constants — weekdays

> `vbSunday` … `vbSaturday` and the two `vbUseSystem` aliases, for
> `Weekday`, `WeekdayName` and `MonthName`.

| Constant | Value | Weekday number |
|---|---|---|
| `vbSunday` | **1** | Sunday |
| `vbMonday` | **2** | Monday |
| `vbTuesday` | 3 | Tuesday |
| `vbWednesday` | 4 | Wednesday |
| `vbThursday` | 5 | Thursday |
| `vbFriday` | 6 | Friday |
| `vbSaturday` | **7** | Saturday |
| `vbUseSystem` | **0** | "take it from the locale" |
| `vbUseSystemDayOfWeek` | **0** | same, for the day-of-week base |

## Example

```vba
Sub Main()
    Debug.Print Weekday(#3/15/2024#)           ' Friday, Sunday = 1
    Debug.Print Weekday(#3/15/2024#, vbMonday) ' Friday, Monday = 1
    Debug.Print WeekdayName(Weekday(#3/15/2024#, vbMonday), False, vbMonday)
    Debug.Print vbSunday
    Debug.Print vbSaturday
    Debug.Print vbUseSystem
    Debug.Print WeekdayName(1, False, vbMonday)
    Debug.Print MonthName(3)
    Debug.Print Weekday(#3/15/2024#, vbUseSystem)
End Sub
```

```
6
5
Friday
1
7
0
Monday
March
6
```

## Gotchas

- ⚠️ **The default base is Sunday = 1**, not Monday. `Weekday(d)` on a
  Friday returns **6**; `Weekday(d, vbMonday)` returns **5**. This is the
  single most common date bug in VBA.
- **`vbMonday` is `2`, not `1`.** The constants are *weekday numbers*, not
  a 0-based "start of week" index. Monday's number is 2 because Sunday
  took 1.
- **`vbUseSystem` / `vbUseSystemDayOfWeek` are both `0`** — "take the base
  from the locale". The emulator has no locale and behaves as US
  (Sunday-first), so `0` is treated as `1`:
  ```vba
  Debug.Print Weekday(#3/15/2024#, vbUseSystem)          ' 6
  Debug.Print Weekday(#3/15/2024#, vbUseSystemDayOfWeek) ' 6
  Debug.Print Weekday(#3/15/2024#, 0)                    ' 6
  ```
  ⚠️ **This used to crash.** Passing `0` raised
  `firstdayofweek must be 1..7 (got 0)` and aborted the whole run — so
  the very constant the emulator exported (`vbUseSystem` = 0) could not
  be used. Fixed in `_FIXED.md` bug 56, found by printing every constant.
- **`WeekdayName` takes the number, then the abbreviation flag, then the
  base** — `WeekdayName(1, False, vbMonday)` is `"Monday"`, not
  `"Sunday"`, because the base rotates the names.
- **`MonthName` has no base argument** — `MonthName(3)` is `"March"`.
- **These constants were missing until 1.0.1.** `Weekday(d, vbMonday)`
  used to raise with the default 0 — see `_FIXED.md` bug 12.

## `Weekday` vs `DatePart("w", …)`

| | `Weekday(d[, base])` | `DatePart("w", d[, base])` |
|---|---|---|
| Returns | the day number | the same number |
| Base | 2nd argument | 3rd argument |
| Emulated | **yes** | via `DatePart` — see `dates/_all.md` |

## Related time constants

`vbCrLf`, `vbCr`, `vbLf`, `vbTab`, `vbNewLine` are **strings**, not
dates — see `vb-enums.md` (they line up with `Chr(13)`, `Chr(10)` etc.)

| Constant | `Asc()` | Meaning |
|---|---|---|
| `vbCr` | 13 | carriage return |
| `vbLf` | 10 | line feed |
| `vbTab` | 9 | tab |
| `vbBack` | 8 | backspace |
| `vbFormFeed` | 12 | form feed |
| `vbVerticalTab` | 11 | vertical tab |
| `vbCrLf` / `vbNewLine` | `Len = 2` | `Chr(13) & Chr(10)` |

## See also

- `dates/weekday.md`, `dates/weekdayname.md`, `dates/monthname.md`
- [vb-enums.md](vb-enums.md) — `vbDate` (`VarType` 7)
- [vb-msgbox.md](vb-msgbox.md), [vb-files.md](vb-files.md)
