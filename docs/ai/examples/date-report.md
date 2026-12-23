# Dates — build, format, difference, month end

> The date functions a report needs, with the values the emulator prints.

```vba
Option Explicit

Sub Main()
    Dim startDate As Date, endDate As Date
    startDate = DateSerial(2024, 1, 31)
    endDate = DateSerial(2024, 3, 15)

    Debug.Print "start = " & Format(startDate, "yyyy-mm-dd")
    Debug.Print "end   = " & Format(endDate, "yyyy-mm-dd")

    Debug.Print "start+1m = " & Format(DateAdd("m", 1, startDate), "yyyy-mm-dd")
    Debug.Print "days = " & DateDiff("d", startDate, endDate)
    Debug.Print "months = " & DateDiff("m", startDate, endDate)

    Debug.Print "year = " & Year(endDate)
    Debug.Print "month = " & Month(endDate)
    Debug.Print "day = " & Day(endDate)

    Debug.Print "weekday = " & Weekday(endDate)
    Debug.Print "weekday_mon = " & Weekday(endDate, vbMonday)
    Debug.Print "name = " & WeekdayName(Weekday(endDate), False, vbSunday)

    Dim y As Long, m As Long
    y = 2024: m = 2
    Debug.Print "feb last = " & Format(DateSerial(y, m + 1, 0), "yyyy-mm-dd")

    Debug.Print "feb29 exists = " & IsDate("2024-02-29")
    Debug.Print "feb30 valid = " & IsDate(DateSerial(2024, 2, 30))

    Debug.Print "month name = " & MonthName(3)
    Debug.Print "short = " & MonthName(3, True)
End Sub
```

```
start = 2024-01-31
end   = 2024-03-15
start+1m = 2024-02-29
days = 44
months = 2
year = 2024
month = 3
day = 15
weekday = 6
weekday_mon = 5
name = Friday
feb last = 2024-02-29
feb29 exists = True
feb30 valid = True
month name = March
short = Mar
```

## The two idioms worth memorising

```vba
' Last day of the month — no magic, just "day 0 of next month"
lastDay = DateSerial(Year(d), Month(d) + 1, 0)

' First day of next month
nextFirst = DateSerial(Year(d), Month(d) + 1, 1)
```

`DateSerial` **normalises** out-of-range parts: month `13` is January of
the next year, day `0` is the last day of the previous month. That is why
`DateSerial(2024, 3, 0)` is `2024-02-29` — a real leap year.

## Gotchas

- ⚠️ **`"m"` is month, `"n"` is minute.** `DateAdd("m", 1, d)` adds a
  month; `DateAdd("n", 1, d)` adds a minute. Getting this wrong is the
  number-one VBA date bug.
- ⚠️ **`DateAdd("m", 1, 2024-01-31)` is `2024-02-29`** — it **clamps** to
  the end of the target month. It does not roll over into March.
- ⚠️ **`Weekday` default is `Sunday = 1`.** The example above is a
  Friday: `6` by default, `5` with `vbMonday`. Always pass the base
  explicitly in new code.
- **`DateDiff` counts *boundaries*, not elapsed time.**
  `DateDiff("d", 2024-01-31, 2024-03-01)` is `30` even though it is a
  month apart by calendar. For whole months use `"m"`, which gives `2`
  for the example (it counts month boundaries crossed).
- **`DateDiff("h"/"n"/"s", …)` truncates**, it does not round. 90 minutes
  is `1` hour. See `_FIXED.md` bug 25.
- **`IsDate(DateSerial(2024, 2, 30))` is `True`** — because `DateSerial`
  already normalised it to `2024-03-01`. `IsDate` tests the *result*, not
  your intent. To validate input, check the string form instead.
- **`Date` is a `Double`** (OLE serial). `Int(d)` is midnight; the
  fractional part is the time. `d1 - d2` is days as a floating number.
- **`Format(d, "yyyy-mm-dd")`** is ISO. `"dd/mm/yyyy"` and `"mm/dd/yyyy"`
  are ambiguous — prefer ISO in anything that leaves the machine.
- **Dates before 1900-03-01 are off by one from Excel.** Measured in the
  emulator:

  | Date | Emulator | Excel |
  |---|---|---|
  | `1899-12-30` | `0` | 0 |
  | `1900-01-01` | **`2`** | **1** |
  | `1900-02-28` | **`60`** | **`60`** ✅ |
  | `1900-02-29` (does not exist) | `61` | `60` |
  | `1900-03-01` | **`61`** | **`61`** ✅ |

  Microsoft's `Date data type` page: *"Negative whole numbers represent
  dates before 30 December 1899"* — the OLE epoch is **1899-12-30**, which
  makes `1900-01-01` serial **2**, not 1. Excel instead counts from
  `1900-01-01 = 1` and inserts a phantom `1900-02-29` (Lotus 1-2-3
  compatibility), which is why the two agree again at `1900-03-01`.

  ⚠️ **Migration:** if you have stored serials for 1900-01-01 …
  1900-02-28 written by Excel, subtract 1. From 1900-03-01 on the values
  are identical.

## A report by month

```vba
Dim mStart As Date, mEnd As Date, i As Long
For i = 1 To 12
    mStart = DateSerial(2024, i, 1)
    mEnd = DateSerial(2024, i + 1, 0)
    Debug.Print Format(mStart, "mmm") & ": " & _
                DateDiff("d", mStart, mEnd) + 1 & " days"
Loop
```

`Jan: 31 days`, `Feb: 29 days` (2024), … — the `+1` is needed because
`DateDiff` counts *differences*, not *inclusive* days.

## See also

- `dates/_all.md` — all 20 date functions
- `constants/vb-date.md` — `vbSunday` … `vbSaturday`
- `builtins/dates/datediff.md` — the truncation rule
- `_FIXED.md` bugs 24–30 (the date bugs found while writing this)
