# MsgBox

> `MsgBox(prompt[, buttons ][, title ]) → Long`

Shows a message and returns which button the user pressed.

| | |
|---|---|
| **Returns** | `Long` — `vbOK`=1, `vbCancel`=2, `vbAbort`=3, `vbRetry`=4, `vbIgnore`=5, `vbYes`=6, `vbNo`=7 |
| **Excel** | waits for the user |
| **Emulator** | `src/interp.rs` — special case (writes to `Interp::output`) |
| **Errors** | none |

## Example

```vba
Sub Main()
    Debug.Print MsgBox("hello")
    Debug.Print MsgBox("are you sure?", vbYesNo)
    If MsgBox("delete?", vbYesNo) = vbYes Then
        Debug.Print "deleted"
    End If
End Sub
```

```
[MsgBox] hello
1
[MsgBox] are you sure?
6
[MsgBox] delete?
deleted
```

In the emulator the prompt is **printed** as `[MsgBox] …` and the call
returns the **first button of the requested set** (see below).

## Which code is returned

`buttons` is a sum of groups; only the low three bits decide the
buttons, so icons and the default-button flags do **not** change the
result:

| `buttons And 7` | Dialog | Returned |
|---|---|---|
| 0 | OK | `vbOK` = **1** |
| 1 | OK / Cancel | `vbOK` = **1** |
| 2 | Abort / Retry / Ignore | `vbAbort` = **3** |
| 3 | Yes / No / Cancel | `vbYes` = **6** |
| 4 | Yes / No | `vbYes` = **6** |
| 5 | Retry / Cancel | `vbRetry` = **4** |

`vbYesNo Or vbCritical Or vbDefaultButton2` → `4 Or 16 Or 256` = `276`,
`276 And 7` = `4` → `vbYes`. Icon and default are ignored, exactly as
Microsoft describes the groups.

## Gotchas

- ⚠️ **There is no dialog.** There is nobody to click a button, so the
  emulator always reports the **first** button. Code that needs a
  specific answer cannot be tested this way — restructure it so the
  decision is a `Function` you can call directly.

  ```vba
  ' Hard to test:
  If MsgBox("Delete?", vbYesNo) = vbYes Then DoDelete

  ' Easy to test:
  If ConfirmDelete() Then DoDelete      ' ConfirmDelete returns True/False
  ```

- **The return value is `Long`, not `Boolean`.** `MsgBox(...) = True` is
  **wrong**: `True` is `-1` and `vbYes` is `6`. Compare against the
  `vb*` constants.
- **The prompt is printed, not shown.** `Interp::output` gets a line
  `[MsgBox] <prompt>` — useful in `doc-verify` and tests; the title is
  **not** printed.
- **Before 1.0.1 this always returned `1`.** A macro written as
  `If MsgBox("…", vbYesNo) = vbYes Then` was silently **always False**,
  so the whole "yes" branch never ran. Fixed — see `_FIXED.md` (bug 49).
- **`MsgBox` used as a statement** (`MsgBox "hi"`) also works; the return
  value is just discarded.
- **Only the first argument is used for the text.** `helpfile` / `context`
  are accepted (they are extra positional args) and ignored.

## Constants

| Constant | Value |
|---|---|
| `vbOKOnly` | 0 |
| `vbOKCancel` | 1 |
| `vbAbortRetryIgnore` | 2 |
| `vbYesNoCancel` | 3 |
| `vbYesNo` | 4 |
| `vbRetryCancel` | 5 |
| `vbCritical` / `vbQuestion` / `vbExclamation` / `vbInformation` | 16 / 32 / 48 / 64 |
| `vbDefaultButton1..4` | 0 / 256 / 512 / 768 |
| `vbOK` / `vbCancel` / `vbAbort` / `vbRetry` / `vbIgnore` / `vbYes` / `vbNo` | 1 / 2 / 3 / 4 / 5 / 6 / 7 |

## See also

- [InputBox](inputbox.md) — the text-entry sibling
- `05-lint.md` — nothing lints `MsgBox`, but a test with no one to click
  it will always take the first branch
- `_all.md` — the whole misc group
