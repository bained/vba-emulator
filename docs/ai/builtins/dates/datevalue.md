# DateValue

> `DateValue(string) → Date`

Parses a date from a string. The **time part is dropped**.

| | |
|---|---|
| **Returns** | `Date` (serial, time part 0) |
| **Excel** | identical for the accepted formats |
| **Emulator** | `src/builtins.rs` — `bi_datevalue` |
| **Errors** | **13** if the string is not a date |

## Accepted formats

| Input | Result |
|---|---|
| `"2024-03-15"` | 45366 |
| `"15.03.2024"` | 45366 |
| `"15/03/2024"` | 45366 |
| `"2024/03/15"` | 45366 |
| `"2024-03-15 10:30"` | 45366 (time dropped) |

Month names (`"15 March 2024"`) are **not** parsed.

## Example

```vba
Debug.Print CDbl(DateValue("2024-03-15"))
Debug.Print Format(DateValue("15.03.2024"), "yyyy-mm-dd")
Debug.Print CDbl(DateValue("2024-03-15 10:30"))
```

```
45366
2024-03-15
45366
```

## Gotchas

- **The time is dropped.** `DateValue("2024-03-15 10:30")` is exactly
  `45366`, not `45366.4375`. Use [`CDate`](cdate.md) if you want the time.
- The month/day order is resolved heuristically: a component above 12 is
  the day, a 4-digit first component is the year. `01/02/2024` is
  **1 February** (day first) — this assumes a European layout. US
  `01/02/2024` (January 2) is **not** distinguished.
- `DateValue("not a date")` raises `Err 13`, same as Excel. ⚠️ **Fixed in
  1.0.1**: the error number was `1`.

## See also

- [CDate](cdate.md) — keeps the time
- [TimeValue](timevalue.md) — time only
- [DateSerial](dateserial.md) — no parsing at all
