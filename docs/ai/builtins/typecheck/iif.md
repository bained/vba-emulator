# IIf

> `IIf(expr, truepart, falsepart) → Variant`

Returns one of two values depending on `expr` — **but evaluates both**.

| | |
|---|---|
| **Returns** | `Variant` |
| **Excel** | identical |
| **Emulator** | `src/builtins.rs` — `bi_iif` |
| **Errors** | whatever the unused branch raises |

## Example

```vba
Debug.Print IIf(1 > 0, "yes", "no")
Debug.Print IIf(1 < 0, "yes", "no")
Debug.Print IIf(True, "str", 99)
```

```
yes
no
str
```

## Gotchas

- ⚠️ **`IIf` is a function, not a statement — both branches are
  evaluated.** Verified: `IIf(True, 1, 1/0)` still raises
  `Err 11` (division by zero), because `1/0` is computed before the
  choice is made. Excel behaves the same.
- **Side effects happen twice.** `IIf(False, MsgBox("A"), MsgBox("B"))`
  prints **both** `A` and `B`. Verified.
- **Do not use `IIf` for guarding.** `IIf(x <> 0, 1 / x, 0)` still
  divides by zero when `x = 0`. Use a real `If` statement:
  ```vba
  If x <> 0 Then r = 1 / x Else r = 0
  ```
- `IIf` is useful only for **cheap** expressions with no side effects.

## See also

- [IsNumeric](isnumeric.md), [IsNull](isnull.md) — common `IIf` guards
  (but see the warning above)
