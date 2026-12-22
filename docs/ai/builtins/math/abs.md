# Abs

> `Abs(number) → number`

The absolute value.

| | |
|---|---|
| **Returns** | a number; `TypeName(Abs(-5))` is **`Double`** in the emulator |
| **Excel** | identical values; Excel's `Abs(-5)` is `Integer`/`Long` |
| **Emulator** | `src/builtins.rs` — `bi_abs` |
| **Errors** | 13 (type mismatch) for a non-numeric argument |

## Example

```vba
Debug.Print Abs(-5)
Debug.Print Abs(5)
Debug.Print Abs(-5.5)
Debug.Print Abs(0)
```

```
5
5
5.5
0
```

## Gotchas

- The **value** always matches Excel. Only the type name differs:
  `TypeName(Abs(-5))` is `Double` here, `Long` in Excel. Values
  compare and print identically, so this only matters if you inspect
  `TypeName` or `VarType` of the result.
- `Abs(Empty)` is `0`.
- Type-suffix form `Abs#` is accepted (same function, `$`/`%` stripped).

## See also

- [Sgn](sgn.md) — sign without the magnitude
- [Int](int.md), [Fix](fix.md) — rounding down / toward zero


## See also

- [Sgn](sgn.md) — sign without the magnitude
- [Int](int.md), [Fix](fix.md) — rounding down / toward zero
