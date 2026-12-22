# IsObject

> `IsObject(identifier) → Boolean`

`True` if the identifier is an object reference.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_isobject` |
| **Errors** | none |

## Example

```vba
Dim o As Object
Debug.Print IsObject(Nothing)
Debug.Print IsObject(o)
Debug.Print IsObject(Empty)
Debug.Print IsObject(Null)
Debug.Print IsObject(5)
Debug.Print IsObject("")
```

```
True
True
False
False
False
```

## Gotchas

- **`IsObject(Nothing)` is `True`.** Microsoft's documentation:
  *"IsObject returns True even if the variable has been set to
  Nothing."* ⚠️ **Fixed in 1.0.1**: it returned `False`. See
  `_FIXED.md`.
- **A declared-but-unassigned `Dim o As Object` is `Nothing`**, so
  `IsObject(o)` is `True` before you ever call `Set`.
- `IsObject(Empty)` and `IsObject(Null)` are `False`.
- `IsObject` tells you the *variable kind*, not whether the reference is
  **valid**. A `Nothing` passes `IsObject` but will raise `Err 91`
  (Object variable not set) if you use it. Guard with
  `If Not o Is Nothing Then`.

## See also

- [IsArray](isarray.md)
- [TypeName](typename.md)
