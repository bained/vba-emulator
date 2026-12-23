# Beep

> `Beep → (nothing)`

Makes the computer beep.

| | |
|---|---|
| **Returns** | nothing (a **statement-like** call) |
| **Excel** | beeps once |
| **Emulator** | `src/builtins.rs` — `bi_beep` (a **no-op**) |
| **Errors** | none |

## Example

```vba
Sub Main()
    Beep
    Debug.Print "after beep"
    Debug.Print "type=" & TypeName(Beep())
    Debug.Print "empty=" & IsEmpty(Beep)
End Sub
```

```
after beep
type=Empty
empty=True
```

The emulator prints nothing and returns `Empty` — there is no sound card
to talk to and a test runner must not beep at the person running it.

## Gotchas

- **It is a no-op in the emulator.** `Beep` exists so that real code that
  calls it **parses and runs**; it does nothing. Do not use it to signal
  anything you intend to test.
- **Both forms are accepted**: `Beep` as a statement and `Beep()` /
  `x = Beep` as an expression. The value is `Empty`, so
  `IsEmpty(Beep())` is `True`.
- **`TypeName(Beep())` is `"Empty"`** — `Beep` has no return value in
  VBA either (it is declared as a statement).
- In Excel `Beep` is silent on machines with no system speaker, and its
  frequency/duration cannot be controlled (unlike `Console.Beep` in
  .NET).
- Do **not** put `Beep` in a tight loop when pasting back into Excel —
  it is a real beep there and will hang the UI while it beeps.

## See also

- [DoEvents](doevents.md) — also a no-op here, but for a different reason
- `_all.md` — the whole misc group
