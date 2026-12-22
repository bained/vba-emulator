# CByte

> `CByte(expression) → Byte`

Converts to an 8-bit unsigned integer (0..255), rounding banker's style.

| | |
|---|---|
| **Returns** | a number |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_cbyte` |
| **Errors** | **6** (Overflow) outside 0..255 |

## Example

```vba
Debug.Print CByte(200)
Debug.Print CByte(0)
Debug.Print CByte(255)
```

```
200
0
255
```

## Gotchas

- The valid range is **0..255**. `CByte(-1)` and `CByte(300)` raise
  `Err 6` (Overflow), matching Excel. The error number was 1 in 1.0.0
  and was fixed in 1.0.1.
- Byte is the type behind `Chr` and binary file I/O. `CByte` is for the
  reverse direction — from a number to a byte.

## See also

- [CInt](cint.md), [CLng](clng.md)
- [Chr](../strings/chr.md), [Asc](../strings/asc.md)

