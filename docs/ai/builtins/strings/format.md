# Format

> `Format(expression[, format[, firstdayofweek[, firstweekofyear]]]) → String`

Formats a number or date as a string.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical for the patterns below; named formats use `$`, not the locale symbol |
| **Emulator** | `src/builtins.rs` — `bi_format`, `format_number` |
| **Errors** | none — an unknown format returns the plain value |

## Numeric patterns

| Pattern | `Format(1234.5, ...)` |
|---|---|
| `"0"` | `1235` |
| `"000"` | `1235` (pad to 3) |
| `"0.00"` | `1234.50` |
| `"#,##0.00"` | `1,234.50` |
| `"0%"` | `123450%` |
| `"0.0"` (1.25) | `1.3` — **rounds half away from zero** |

## Named numeric formats

| Name | `Format(1234.5, ...)` |
|---|---|
| `"General Number"` / `"General"` | `1234.5` |
| `"Fixed"` | `1234.50` |
| `"Standard"` | `1,234.50` |
| `"Currency"` | `$1,234.50` |
| `"Percent"` | `123450.00%` |
| `"Yes/No"` | `Yes` (non-zero) / `No` |
| `"True/False"` | `True` / `False` |
| `"On/Off"` | `On` / `Off` |

## Named date formats

| Name | `Format(DateSerial(2024,3,15), ...)` |
|---|---|
| `"Long Date"` | `Friday, March 15, 2024` |
| `"Short Date"` | `15/03/2024` |
| `"Medium Date"` | `15-Mar-2024` |
| `"Long Time"` | `hh:mm:ss` tokens |
| `"Short Time"` | `hh:mm` tokens |

## Custom date tokens

| Token | Meaning | Example |
|---|---|---|
| `yyyy` | 4-digit year | `2024` |
| `yy` | 2-digit year | `24` |
| `m` / `mm` | month number | `3` / `03` |
| `mmm` / `mmmm` | month name | `Mar` / `March` |
| `d` / `dd` | day number | `5` / `05` |
| `ddd` / `dddd` | day name | `Fri` / `Friday` |
| `h` / `hh` | hour | `14` |
| `n` / `nn` | **minute** (n, not m — m is month) | `5` / `05` |
| `s` / `ss` | second | `9` / `09` |

## A **number** with a date format is formatted as a date

Excel does not care whether the value is `Date`-typed — it formats by the
**format**, not by the type. Measured in Excel 16.0 (since v1.0.4):

```vba
Dim d As Date
d = DateSerial(2024, 3, 15)

Debug.Print Format$(d, "yyyy-mm-dd")        ' 2024-03-15   (Date)
Debug.Print Format$(CDbl(d), "yyyy-mm-dd")  ' 2024-03-15   (Double!)
Debug.Print Format$(45366, "yyyy-mm-dd")    ' 2024-03-15   (Long)
Debug.Print Format$(45366, "d")             ' 15           (single letter)
Debug.Print Format$(45366, "mm")            ' 03
```

This matters when a date comes from a cell or from `CDbl()` — the variable
is then `Double`, and before v1.0.4 the emulator returned `45366`.

⚠️ **Numeric formats stay numeric.** `"Standard"` contains a `d` and
`"Currency"` contains an `n`, but they are number formats:

```vba
Debug.Print Format$(1234.5, "Standard")     ' 1,234.50
Debug.Print Format$(1234.5, "#,##0.00")     ' 1,234.50
Debug.Print Format$(5, "#")                 ' 5
```

The decision is by fact, not by guessing: `date::format_date_serial_checked`
returns `None` when the format has no date/time token, and the named
numeric formats are excluded explicitly.
| `AM/PM` | 12-hour marker | `PM` |

## Example

```vba
Debug.Print Format(7, "000")
Debug.Print Format(1234.5, "#,##0.00")
Debug.Print Format(0.25, "0%")
Debug.Print Format(1234.5, "Standard")
Debug.Print Format(1234.5, "Currency")

Dim d As Date
d = DateSerial(2024, 3, 15)
Debug.Print Format(d, "yyyy-mm-dd")
Debug.Print Format(d, "dddd")
Debug.Print Format(d, "Long Date")
```

```
007
1,234.50
25%
1,234.50
$1,234.50
2024-03-15
Friday
Friday, March 15, 2024
```

## Gotchas

- **`n` is minutes, `m` is months.** `"hh:mm"` uses `mm` for minutes — but
  inside a time format VBA still reads `mm` as month unless it is
  adjacent to `h`. Use `nn` when in doubt.
- **Rounding for `0`/`#` patterns is half-away-from-zero**, not banker's:
  `Format(1.25, "0.0")` is `"1.3"`. This differs from
  [`Round`](../math/round.md), which is banker's.
- `Format(x)` with no format returns the plain value (same as `CStr`).
- `Format(x, "")` returns the plain value.
- ⚠️ **`Currency` uses `$`**, because the emulator has no locale. Bulgarian
  Excel would produce `1 234,50 лв.`. Documented difference.
- ⚠️ **Named date formats** produce a fixed English form, not the locale's
  form. `"Long Date"` in a Bulgarian Excel gives `15 март 2024 г.`; here
  it is `Friday, March 15, 2024`.
- ⚠️ **Fixed in 1.0.1:** named number formats were ignored
  (`Format(1234.5, "Standard")` gave `1235`), and named date formats were
  mangled (`Format(d, "Long Date")` gave `Lo0g 15ate`, because `n` and `d`
  in the words were read as format tokens). See `_FIXED.md` BUG 20, 21.

## See also

- [CStr](cstr.md) — plain conversion, no formatting
- [Round](../math/round.md) — banker's rounding (differs!)
- [MonthName](../dates/monthname.md) — month as a name
