# DoEvents

> `DoEvents[( )] → Long`

In Excel: hands control back to Windows so the UI can repaint and the
user can press buttons during a long loop.

| | |
|---|---|
| **Returns** | nothing useful — the emulator returns `Empty` |
| **Excel** | `Long` (number of open forms) |
| **Emulator** | `src/builtins.rs` — `bi_doevents` (a **no-op**) |
| **Errors** | none |

## Example

```vba
Sub Main()
    DoEvents
    Debug.Print "after doevents"
    Debug.Print "type=" & TypeName(DoEvents())
    Debug.Print "empty=" & IsEmpty(DoEvents)
End Sub
```

```
after doevents
type=Empty
empty=True
```

## Gotchas

- **It does nothing in the emulator, and that is correct.** There is no
  message pump and no UI. `DoEvents` exists so that
  `Do While … : DoEvents : Loop` progress loops from real macros parse
  and run unchanged.
- **Both forms are accepted**: bare `DoEvents` and `DoEvents()`.
- **Do not use the return value.** In Excel it is the number of open
  forms (so `0` normally), but relying on it is meaningless. Here it is
  `Empty`.
- **`DoEvents` is not a sleep.** In Excel it returns immediately if there
  is nothing to process. If you need to wait, use `Sleep` (a Windows API
  declaration, not available here) or `Timer` polling:
  ```vba
  Dim t As Single
  t = Timer
  Do While Timer - t < 1.5
      DoEvents          ' no-op here, but harmless
  Loop
  ```
- **A tight `DoEvents` loop is a busy-wait** in Excel — it burns a core.
  Prefer raising a `Application.EnableEvents = False` scope around bulk
  work rather than pumping messages thousands of times.
- In a test runner, `DoEvents` in a loop would be an infinite loop **only
  if** the loop condition depended on the UI. Since the emulator has no
  UI, such a loop never terminates — write tests that do not depend on
  user input.

## See also

- [Beep](beep.md) — also a no-op, for a different reason
- `_all.md` — the whole misc group
