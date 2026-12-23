# InputBox

> `InputBox(prompt[, title][, default]) → String`

Asks the user to type something.

| | |
|---|---|
| **Returns** | `String` — the typed text, or `""` when cancelled |
| **Excel** | returns what the user typed; `""` on Cancel |
| **Emulator** | `src/interp.rs` — special case (writes to `Interp::output`) |
| **Errors** | none |

## Example

```vba
Sub Main()
    Dim s As String
    s = InputBox("your name")
    Debug.Print "[" & s & "]"
    Debug.Print TypeName(InputBox("x"))
    Debug.Print IsNull(InputBox("x"))
End Sub
```

```
[InputBox] your name
[]
[InputBox] x
String
[InputBox] x
False
```

In the emulator the prompt is **printed** as `[InputBox] …` and the call
returns an **empty `String`** — nobody can type.

## Gotchas

- ⚠️ **There is no dialog and no typing.** You always get `""`. Any
  macro that branches on the user's answer cannot be exercised through
  `InputBox` — factor the decision out into a parameter:

  ```vba
  ' Hard to test:
  name = InputBox("Name?")
  If name = "" Then Exit Sub

  ' Easy to test:
  Sub DoWork(name As String)      ' call with "Ada" in a test
  ```

- **`""` means Cancel — and that is also "typed nothing".** VBA cannot
  tell them apart, so neither can the emulator. Microsoft: *"If the user
  chooses Cancel, the function returns a zero-length string ("")."*
- **It is `String`, not `Null`.** `IsNull(InputBox(...))` is `False`.
  (Excel's **`Application.InputBox`** — with a type parameter — returns
  `False` on Cancel; that is a different function and is not emulated.)
- **The `default` argument is ignored** — the emulator has no text box to
  prefill, and it always returns `""`. Do not rely on
  `InputBox("p", "t", "dflt")` giving `"dflt"`.
- **The title is not printed.** Only the prompt goes to
  `Interp::output` as `[InputBox] <prompt>`.
- **255-character limit / 254 after truncation** is Excel's text box
  limit. It does not apply here because nothing can be entered, but keep
  it in mind when porting: silently truncated input is a real Excel
  behaviour.
- **Beware of calling it twice.** Arguments are evaluated eagerly, so
  `IsNull(InputBox("x"))` prints `[InputBox] x` twice. Store the result
  in a variable if you need it more than once.

## `InputBox` vs `Application.InputBox`

| | `InputBox` (VBA) | `Application.InputBox` (Excel) |
|---|---|---|
| Return | `String` | `Variant` — typed by the `Type` argument |
| Cancel | `""` | `False` |
| Numbers | come back as text | come back as numbers |
| Emulated | **yes** (as a stub) | **no** |

## See also

- [MsgBox](msgbox.md) — the message-only sibling
- [IsNull](../typecheck/isnull.md) — why `IsNull` on this is `False`
- `_all.md` — the whole misc group
