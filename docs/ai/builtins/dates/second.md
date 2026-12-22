# Second

> `Second(time) → Integer`

The second (0–59) of a time.

| | |
|---|---|
| **Returns** | `Integer` 0..59 |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_second` |
| **Errors** | **13** if the argument is not a date/time |

## Example

```vba
Debug.Print Second(TimeSerial(14, 5, 9))
Debug.Print Second(TimeSerial(14, 5, 0))
```

```
9
0
```

## Gotchas

- Truncates any fractional second — Excel stores whole seconds in a
  `Date`.
- Combine with `Hour`/`Minute` to build a 24-hour timestamp:
  `Format(Hour(t), "00") & ":" & Format(Minute(t), "00")`.

## See also

- [Hour](hour.md), [Minute](minute.md)
- [TimeSerial](timeserial.md)
