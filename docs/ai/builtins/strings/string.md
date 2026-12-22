# String

> `String(number, character) → String`

Repeats one character `number` times.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_string` |
| **Errors** | 5 for a negative count |

## Example

```vba
Debug.Print "[" & String(3, "*") & "]"
Debug.Print "[" & String(3, 65) & "]"
Debug.Print Len(String(0, "x"))
```

```
[***]
[AAA]
0
```

## Gotchas

- `character` may be a **number** as well as a one-character string:
  `String(3, 65)` is `"AAA"`, because 65 is the code for `A`. This is
  Excel's behaviour and it is reproduced here. ⚠️ **Fixed in 1.0.1**: the
  number was stringified, so `String(3, 65)` gave `"666"`.
- `String(0, "x")` is `""`.
- **`String(-1, "x")` raises `Err 5`**, like Excel. Fixed in 1.0.1.
- `String$` is accepted.
- For spaces specifically, [`Space`](space.md) is clearer.

## See also

- [Space](space.md) — spaces only
- [Chr](chr.md) — the character for a code

