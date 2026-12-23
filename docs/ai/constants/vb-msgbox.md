# `vb*` MsgBox constants

> Two different enumerations, often confused: **styles** (what to show,
> 2nd argument) and **results** (what was clicked, return value).

## Styles — `buttons` argument (`VbMsgBoxStyle`)

| Constant | Value | Buttons |
|---|---|---|
| `vbOKOnly` | **0** | OK |
| `vbOKCancel` | **1** | OK, Cancel |
| `vbAbortRetryIgnore` | **2** | Abort, Retry, Ignore |
| `vbYesNoCancel` | **3** | Yes, No, Cancel |
| `vbYesNo` | **4** | Yes, No |
| `vbRetryCancel` | **5** | Retry, Cancel |

| Icon | Value |
|---|---|
| `vbCritical` | **16** |
| `vbQuestion` | **32** |
| `vbExclamation` | **48** |
| `vbInformation` | **64** |

## Results — the return value (`VbMsgBoxResult`)

| Constant | Value |
|---|---|
| `vbOK` | **1** |
| `vbCancel` | **2** |
| `vbAbort` | **3** |
| `vbRetry` | **4** |
| `vbIgnore` | **5** |
| `vbYes` | **6** |
| `vbNo` | **7** |

## Example

```vba
Sub Main()
    Debug.Print vbYesNo      ' style
    Debug.Print vbYes        ' result
    Debug.Print MsgBox("ok?", vbYesNo)
    Debug.Print MsgBox("ok?", vbOKOnly)
    Debug.Print MsgBox("ok?", vbRetryCancel)
    Debug.Print vbYesNo Or vbCritical    ' combine, no undefined names
End Sub
```

```
4
6
[MsgBox] ok?
6
[MsgBox] ok?
1
[MsgBox] ok?
4
20
```

Each `MsgBox` prints its prompt (`[MsgBox] ok?`) and then the code. Read
`out.last()` if you only want the number.

## Gotchas

- ⚠️ **`vbYesNo` (4) and `vbYes` (6) are different constants** from
  different enums. Passing `vbYes` as the `buttons` argument is a bug:
  `4 And 7 = 4` — but `6` is not a valid style at all. Use `vbYesNo` to
  ask and `vbYes` to compare.
- ⚠️ **`vbOK` is `1`, `vbOKOnly` is `0`.** Do not use `vbOK` as a style:
  `1` means **OK/Cancel**, not "OK only".
- **Icons combine with `Or`** and do not change the result:
  ```vba
  MsgBox "sure?", vbYesNo Or vbQuestion     ' 4 Or 32 = 36
  ```
- **The emulator returns the first button** of the requested set, since
  nobody can click — see `misc/msgbox.md`. Before 1.0.1 it returned `1`
  unconditionally, which made `= vbYes` silently always `False`
  (`_FIXED.md` bug 49).
- **Comparing to `True` is wrong:** `MsgBox(...) = True` is `False`
  because `True` is `-1` and the results are 1–7.
- **`vbDefaultButton2/3/4` (256/512/768) are not exported** by the
  emulator — they are accepted if you write the number, and ignored.
- **`vbMsgBoxHelpButton` (16384), `vbSystemModal` (4096)** likewise: not
  exported, accepted as numbers.

## The grouping rule (why `buttons And 7` matters)

Microsoft's `MsgBox` page splits `buttons` into four groups:

| Group | Values | Controls |
|---|---|---|
| buttons | **0–5** | which buttons |
| icon | 16 / 32 / 48 / 64 | which icon |
| default | 0 / 256 / 512 / 768 | which button is default |
| modality | 0 / 4096 / 65536 | how modal |

Only the **first group** decides the **result**. That is why
`MsgBox(..., vbYesNo Or vbCritical)` → `20`, and `20 And 7 = 4` → `vbYes`.

⚠️ **The default-button and modality constants do not exist here**
(`vbDefaultButton2`, `vbSystemModal`, `vbMsgBoxHelpButton`), so
Microsoft's `vbYesNo Or vbCritical Or vbDefaultButton2` example cannot be
written in this emulator — 276 only appears if you use the **literal**
number:

```vba
Debug.Print 276 And 7        ' 4  -> vbYes
MsgBox "x", 276              ' accepted: the number is just an argument
```

## See also

- `misc/msgbox.md` — the function, with the measured return table
- [vb-enums.md](vb-enums.md) — `vbObjectError`, `VarType`, compare
- [vb-files.md](vb-files.md), [vb-color.md](vb-color.md), [vb-date.md](vb-date.md)
- `_FIXED.md` — bug 49
