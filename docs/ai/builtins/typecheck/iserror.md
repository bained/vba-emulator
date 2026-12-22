# IsError

> `IsError(expression) → Boolean`

`True` if the expression is an **error value** (`CVErr(...)`).

| | |
|---|---|
| **Returns** | `Boolean` — always `False` in the emulator |
| **Excel** | identical for non-error values |
| **Emulator** | `src/builtins.rs` — `bi_iserror` |
| **Errors** | none |

## Example

```vba
Debug.Print IsError(5)
Debug.Print IsError("x")
Debug.Print IsError(Null)
```

```
False
False
False
```

## Gotchas

- ⚠️ **The emulator always returns `False`.** There is no error *value*
  type — errors are `Result::Err` in the interpreter, not a value that
  can be stored in a Variant. So `CVErr(13)` is not constructible.
- In Excel, `IsError(CVErr(13))` is `True`, and `IsError` is used after
  `Application.Match` / `WorksheetFunction` calls that return error
  values. **Neither exists here**, so `IsError` has no purpose in this
  emulator.
- If you need error handling, use `On Error` / `Err.Number` — see the
  statements reference.

## See also

- [IsNull](isnull.md), [IsNumeric](isnumeric.md)
