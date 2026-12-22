# Right

> `Right(string, length) → String`

The last `length` characters.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_right` |
| **Errors** | **5** if `length < 0` |

## Example

```vba
Debug.Print "[" & Right("Hello", 2) & "]"
Debug.Print "[" & Right("Hi", 5) & "]"
Debug.Print "[" & Right("Hello", 0) & "]"
```

```
[lo]
[Hi]
[]
```

## Gotchas

- **Non-destructive**: a `length` larger than the string returns the whole
  string — **no error**. `Right("Hi", 5)` is `"Hi"`.
- `length = 0` returns `""`.
- ⚠️ **Fixed in 1.0.1:** `Right("Hello", -1)` used to return `""` silently.
  Excel raises **Err 5**, and so does the emulator now.
- Counts **characters**, not bytes.

## See also

- [Left](left.md), [Mid](mid.md)
