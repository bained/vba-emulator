# Join

> `Join(array[, delimiter]) → String`

Concatenates the elements of an array into one string.

| | |
|---|---|
| **Returns** | `String` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_join` |
| **Errors** | 13 for a non-array |

## Example

```vba
Dim a
a = Array("x", "y", "z")
Debug.Print Join(a, "+")
Debug.Print Join(Split("a,b,c", ","), "-")
Debug.Print Join(a)
```

```
x+y+z
a-b-c
x y z
```

## Gotchas

- **Default delimiter is a single space** — `Join(a)` is `"x y z"`.
- Works on the array's `LBound..UBound` order, so the result order is
  the array order. A `Split` array is 0-based; a `Dim a(1 To 3)` array is
  1-based. `Join` handles both.
- `Join` on an empty array returns `""`.
- `Join` does **not** quote or escape — build CSV by hand if fields can
  contain the delimiter.

## See also

- [Split](split.md) — the inverse
- [Array](../arrays/array.md)
