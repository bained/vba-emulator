# IsMissing

> `IsMissing(argname) → Boolean`

`True` if an `Optional` parameter was not supplied.

| | |
|---|---|
| **Returns** | `Boolean` |
| **Excel** | identical for a genuine skipped `Optional` |
| **Emulator** | `src/builtins.rs` — `bi_ismissing` |
| **Errors** | none |

## Example

```vba
Sub Probe(Optional x)
    Debug.Print IsMissing(x)
End Sub

Sub Main()
    Probe           ' True
    Probe 1         ' False
    Probe Empty     ' False — passed explicitly
End Sub
```

```
True
False
False
```

## Gotchas

- **Only meaningful inside a procedure, for an `Optional` argument.**
  Outside, it applies to whatever value is there.
- The emulator approximates this by testing for `Empty`. So
  `Probe Empty` (passing `Empty` explicitly) is **indistinguishable**
  from `Probe` — both report `True` in the emulator and `False`/`True`
  respectively in Excel.
- The **safe idiom** is a default value instead:
  ```vba
  Sub Probe(Optional x = 0)   ' x is 0 when skipped
  ```
  That works identically in both, and you never need `IsMissing`.

## See also

- [IsEmpty](isempty.md) — the underlying test
