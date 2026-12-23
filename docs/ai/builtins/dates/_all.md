# Date functions — all of them

| Function | Signature | Short |
|---|---|---|
| [CDate](cdate.md) | `CDate(x)` | to Date (keeps time) |
| [Date](date.md) | `Date()` | today, midnight |
| [DateAdd](dateadd.md) | `DateAdd(interval, n, d)` | add an interval |
| [DateDiff](datediff.md) | `DateDiff(interval, d1, d2)` | difference |
| [DateSerial](dateserial.md) | `DateSerial(y, m, d[, h[, mi[, s]]])` | build a date |
| [DateValue](datevalue.md) | `DateValue(s)` | parse, date only |
| [Day](day.md) | `Day(d)` | day of month |
| [Hour](hour.md) | `Hour(t)` | hour 0..23 |
| [Minute](minute.md) | `Minute(t)` | minute 0..59 |
| [Month](month.md) | `Month(d)` | month 1..12 |
| [MonthName](monthname.md) | `MonthName(m[, abbrev])` | "March" |
| [Now](now.md) | `Now()` | date and time |
| [Second](second.md) | `Second(t)` | second 0..59 |
| [Time](time.md) | `Time()` | time only |
| [TimeSerial](timeserial.md) | `TimeSerial(h, m, s)` | build a time |
| [TimeValue](timevalue.md) | `TimeValue(s)` | parse, time only |
| [Timer](timer.md) | `Timer()` | seconds since midnight |
| [Weekday](weekday.md) | `Weekday(d[, firstday])` | day of week number |
| [WeekdayName](weekdayname.md) | `WeekdayName(n[, abbrev[, firstday]])` | "Friday" |
| [Year](year.md) | `Year(d)` | year |

## Interval letters (`DateAdd`, `DateDiff`)

| Letter | Unit |
|---|---|
| `yyyy` | year |
| `q` | quarter |
| `m` | **month** |
| `y` | day of year (= `d`) |
| `d` | day |
| `w` | weekday (= `d`) |
| `ww` | week |
| `h` | hour |
| `n` | **minute** |
| `s` | second |

## The traps, in one place

```
"m" = month, "n" = minute          the #1 source of VBA date bugs
DateDiff("yyyy", 2023-12-31, 2024-01-01) = 1     boundary, not elapsed
DateDiff("h", d, d+90min) = 1                    truncates, does not round
DateAdd("m", 1, 2024-01-31) = 2024-02-29         clamps to month end
DateSerial(2024, 3+1, 0) = 2024-03-31            last day of month
Weekday default = Sunday=1                       US convention
WeekdayName(1, False, vbMonday) = "Monday"       not "Sunday"
TimeSerial(25,0,0) = 01:00                       wraps
TimeValue("25:00") = Err 13                      rejects — different!
DateValue("2024-03-15 10:30") = 45366            drops the time
CDate("2024-03-15 10:30") = 45366.4375           keeps it
CDate("45366") = Err 13                          numeric strings do not parse
```

## Common idioms

```vba
' Last day of the month
lastDay = DateSerial(Year(d), Month(d) + 1, 0)

' First day of next month
nextFirst = DateSerial(Year(d), Month(d) + 1, 1)

' Weekday name, Monday-first
name = WeekdayName(Weekday(d, vbMonday), False, vbMonday)

' Age in whole years
age = DateDiff("yyyy", born, Now())

' Add business days (skips Sat/Sun)
Do While n > 0
    d = DateAdd("d", 1, d)
    If Weekday(d, vbMonday) <= 5 Then n = n - 1
Loop
```

## Differences from Excel

| Feature | Difference |
|---|---|
| Serial for 1900-01-01..1900-02-28 | **2..60** (Excel 1..60 — Lotus bug) |
| `Date$` | returns a `Date`, not a `String` |
| `MonthName` / `WeekdayName` | English names, not the locale's |
| `DateValue` date order | European heuristic (day first when ambiguous) |

Everything else matches, including the error numbers. Those were wrong
in v1.0.0 — see `_FIXED.md` (bugs 24–30).
