# TimeValue

> `TimeValue(string) → Date`

Parses a time from a string. The date part is 0 (serial < 1).

| | |
|---|---|
| **Returns** | `Date` (a time, 0.0 to 0.9999…) |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_timevalue` |
| **Errors** | **13** if the string is not a time |

## Example

```vba
Debug.Print CDbl(TimeValue("10:30"))
Debug.Print CDbl(TimeValue("10:30:00"))
Debug.Print CDbl(TimeValue("18:00"))
Debug.Print CDbl(TimeValue("2024-03-15 10:30"))
```

```
0.4375
0.4375
0.75
0.4375
```

## Gotchas

- **The date part is discarded.** `TimeValue("2024-03-15 10:30")` is
  exactly `0.4375` — the time only.
- **Hours must be 0..23**, minutes/seconds 0..59. `TimeValue("25:00")`
  raises `Err 13`. ⚠️ **Fixed in 1.0.1**: it used to wrap silently to
  `01:00`. See `_FIXED.md`.
- Accepts `HH:MM` and `HH:MM:SS`, with an optional `AM`/`PM` suffix.
- For a date with the time kept, use [`CDate`](cdate.md).

## See also

- [DateValue](datevalue.md) — date only
- [CDate](cdate.md) — keeps both parts
- [TimeSerial](timeserial.md) — no parsing
