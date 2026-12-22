# IsNull

> `IsNull(expression) → Boolean`

`True` only if the value is `Null`.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_isnull` |
| **Errors** | none |

## Example

```vba
Dim v
Debug.Print IsNull(Null)
Debug.Print IsNull(Empty)
Debug.Print IsNull(v)
Debug.Print IsNull("")
Debug.Print IsNull(0)
```

```
True
False
False
False
False
```

## Gotchas

- **`Null` propagates through almost every expression.** `Null + 1` is
  `Null`, `"a" & Null` is `"a"`, `Null = Null` is `Null` (not `True`).
  This is why you test with `IsNull` and never with `= Null`.
- **`IsNull(Empty)` is `False`.** `Empty` and `Null` are different
  states. See [IsEmpty](isempty.md).
- `IsNull(Null = Null)` is `True` — the inner comparison yields `Null`.
- Use this before [`Len`](../strings/len.md), which returns `Null` for a
  `Null` argument.

## See also

- [IsEmpty](isempty.md) — the other "no value"
- [Len](../strings/len.md) — propagates `Null`
