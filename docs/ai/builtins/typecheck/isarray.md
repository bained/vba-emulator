# IsArray

> `IsArray(varname) → Boolean`

`True` if the variable holds an array.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_isarray` |
| **Errors** | none |

## Example

```vba
Dim a(3) As Long
Dim v
Debug.Print IsArray(a)
Debug.Print IsArray(Array())
Debug.Print IsArray(v)
Debug.Print IsArray(5)
```

```
True
True
False
False
```

## Gotchas

- `IsArray` on an **uninitialized** Variant (`Dim v`) is `False`, even
  though you could later assign an array to `v`.
- `Array()` with no elements is still an **array** — `IsArray` is `True`.
- Works on a `Variant` holding an array and on a typed (`Dim a() As Long`)
  array alike.
- Combine with [`LBound`](../arrays/lbound.md)/[`UBound`](../arrays/ubound.md)
  to inspect. `UBound` on a non-array raises `Err 13`.

## See also

- [Array](../arrays/array.md)
- [LBound](../arrays/lbound.md), [UBound](../arrays/ubound.md)
- [IsObject](isobject.md)
