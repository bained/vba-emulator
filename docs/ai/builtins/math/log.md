# Log

> `Log(number) → Double`

Natural logarithm (base **e**), not base 10.

| | |
|---|---|
| **Returns** | `Double` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_log` |
| **Errors** | **5** (Invalid procedure call) for `x <= 0` |

## Example

```vba
Debug.Print Log(1)
Debug.Print Log(Exp(1))
Debug.Print Log(100) / Log(10)
```

```
0
1
2
```

## Gotchas

- **`Log` is natural (base e), not base 10.** VBA has no `Log10`.
  For base 10 use `Log(x) / Log(10)`, or `Log(x) / 2.302585092994046`.
- `Log(100) / Log(10)` is **exactly** `2` in this emulator, but be
  careful: in general `Log(a) / Log(b)` accumulates floating-point error.
  `Log(1000) / Log(10)` gives `2.9999999999999996` on some platforms.
  Never compare such a result with `= 3`.
- `Log(0)` and `Log(-1)` raise **`Err 5`** with the message
  "Invalid procedure call or argument", matching Excel. (1.0.0 raised
  `Err 1`; fixed in 1.0.1.)

## See also

- [Exp](exp.md) — e to the power x (inverse)
- [Sqr](sqr.md)
