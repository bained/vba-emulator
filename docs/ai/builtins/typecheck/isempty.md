# IsEmpty

> `IsEmpty(expression) → Boolean`

`True` only if the value is the uninitialized `Empty`.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_isempty` |
| **Errors** | none |

## Example

```vba
Dim v
Debug.Print IsEmpty(v)
Debug.Print IsEmpty(Empty)
Debug.Print IsEmpty(0)
Debug.Print IsEmpty("")
Debug.Print IsEmpty(Null)
```

```
True
True
False
False
False
```

## Gotchas

- **`Empty` is not `0` and not `""`.** An uninitialized Variant is
  `Empty`; once you assign `0` or `""` it is no longer empty. Excel
  behaves the same.
- **`Empty` is not `Null`.** `IsEmpty(Null)` is `False`. They are
  different states — see [IsNull](isnull.md).
- `IsEmpty(Empty)` is `True` — the literal `Empty` keyword is the same
  state.
- A typed variable (`Dim n As Long`) is never `Empty`; it starts at `0`.

## See also

- [IsNull](isnull.md) — a different "no value"
- [IsMissing](ismissing.md) — a skipped `Optional` argument
