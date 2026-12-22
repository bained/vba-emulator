# CInt

> `CInt(expression) → Integer`

Converts to a 16-bit Integer using **banker's rounding**.

| | |
|---|---|
| **Returns** | a number |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cint` |
| **Errors** | **6** (Overflow) outside -32768..32767; 13 for non-numeric |

## Example

```vba
Debug.Print CInt(2.5)
Debug.Print CInt(3.5)
Debug.Print CInt(-2.5)
Debug.Print CInt(True)
Debug.Print CInt("42")
```

```
2
4
-2
-1
42
```

## Gotchas

- **Banker's rounding, not half-up.** `CInt(2.5)` is `2`, `CInt(3.5)` is `4`.
  If you need half-up, use `Int(x + 0.5)` for positives.
- **`CInt(True)` is `-1`**, not `1`. This is the classic VBA trap.
- **Overflow is checked.** `CInt(40000)` raises `Err 6`, exactly like
  Excel. This was broken in 1.0.0 (it returned 40000) and fixed in
  1.0.1 — the emulator used to be *more permissive* than Excel, which
  is the opposite of what this tool is for.
- `Int` is 16-bit. For counters and IDs use [`CLng`](clng.md).
- `CInt(Empty)` is `0`.

## See also

- [CLng](clng.md) — 32-bit
- [CDbl](cdbl.md), [CSng](csng.md), [CByte](cbyte.md), [CBool](cbool.md)
- [Round](round.md) — same rounding rule


