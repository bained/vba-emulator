# Hour

> `Hour(time) → Integer`

The hour (0–23) of a time.

| | |
|---|---|
| **Returns** | `Integer` 0..23 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_hour` |
| **Errors** | **13** if the argument is not a date/time |

## Example

```vba
Debug.Print Hour(TimeSerial(14, 5, 9))
Debug.Print Hour(TimeSerial(0, 30, 0))
Debug.Print Hour(0.5)
Debug.Print Hour(DateSerial(2024, 1, 1))
```

```
14
0
12
0
```

## Gotchas

- **24-hour clock**, always 0..23. There is no AM/PM.
- `Hour(0.5)` is `12` — 0.5 is noon.
- A date with no time has hour `0`.

## See also

- [Minute](minute.md), [Second](second.md)
- [TimeSerial](timeserial.md)
