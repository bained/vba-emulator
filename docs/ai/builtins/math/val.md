# Val

> `Val(string) → Double`

Parses the leading number from a string. Stops at the first character
that cannot be part of a number; never raises an error.

| | |
|---|---|
| **Returns** | `Double` (`0` when nothing parses) |
| **Excel** | identical for decimal input; **differs for hex/octal** — see gotcha |
| **Emulator** | `src/builtins.rs` — `bi_val` |
| **Errors** | none — `Val` never raises |

## Example

```vba
Debug.Print Val("  12.5abc")
Debug.Print Val("abc")
Debug.Print Val("-3.5")
Debug.Print Val("")
Debug.Print Val("&H10")
Debug.Print Val("&O17")
```

```
12.5
0
-3.5
0
16
15
```

## Gotchas

- Stops at the first non-numeric character. `Val("12.5abc")` is `12.5`,
  `Val("abc12")` is `0`.
- Leading whitespace is skipped. `Val(" 42")` is `42`.
- **Hex and octal prefixes work**, like Excel: `Val("&H10")` is `16`,
  `Val("&O17")` is `15`. Case-insensitive (`&hFF` = 255). This was
  broken in 1.0.0 and fixed in 1.0.1.
- `Val` uses `.` as the decimal separator only — a comma stops parsing.
  (`CDbl` accepts a comma; `Val` does not. They are not interchangeable.)
- `Val` never raises. Non-numeric input gives `0`, not an error. Use
  [IsNumeric](../typecheck/isnumeric.md) or [CDbl](cdbl.md) when you need
  to reject bad input.

## See also

- [CDbl](cdbl.md) — strict conversion that raises on bad input
- [IsNumeric](../typecheck/isnumeric.md) — test before converting
- [Hex](hex.md), [Oct](oct.md) — the inverse direction

