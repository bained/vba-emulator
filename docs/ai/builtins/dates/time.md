# Time

> `Time() → Date`

The current time of day, with the date part omitted (serial < 1).

| | |
|---|---|
| **Returns** | `Date` (a time) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_time` |
| **Errors** | none |

## Example

```vba
Debug.Print CDbl(Time) < 1
Debug.Print IsDate(Time)
```

```
True
True
```

## Gotchas

- The serial is a **fraction of a day** (0.0 to 0.9999…). `CDbl(Time)`
  is below 1.
- `Debug.Print Time` shows the value through the date formatter, so you
  may see `30.12.1899 14:05:09`. That is serial 0.587… — the epoch date
  plus the time. Use `Format(Time, "hh:mm:ss")` for a clean readout.
- **Not deterministic** — do not assert on the exact value.

## See also

- [Now](now.md), [Date](date.md), [Timer](timer.md)
- [TimeSerial](timeserial.md), [TimeValue](timevalue.md)
