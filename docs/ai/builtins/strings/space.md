# Space

> `Space(number) → String`

A string of `number` spaces.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_space` |
| **Errors** | 5 for a negative argument |

## Example

```vba
Debug.Print Len(Space(3))
Debug.Print "[" & Space(3) & "]"
Debug.Print Len(Space(0))
```

```
3
[   ]
0
```

## Gotchas

- `Space(0)` is `""` — no error.
- **`Space(-1)` raises `Err 5`**, like Excel. Fixed in 1.0.1 (it used to
  return `""` silently).
- For indentation inside generated text, `Space(n)` is clearer than
  `String(n, " ")`.
- `Space$` is accepted.

## See also

- [String](string.md) — repeat any character

