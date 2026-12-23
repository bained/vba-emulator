# Misc functions — all of them

> 7 functions. Two of them (`Beep`, `DoEvents`) are **no-ops here**;
> one (`ShellWait`) **does not exist in VBA**.

| Function | Signature | Short |
|---|---|---|
| [Beep](beep.md) | `Beep` | a **no-op** here; exists so code parses |
| [DoEvents](doevents.md) | `DoEvents` | a **no-op** here; Excel pumps the UI |
| [Environ](environ.md) | `Environ(name \| n)` | environment variable / whole row |
| [InputBox](inputbox.md) | `InputBox(prompt[, title][, default])` | **stub** — prints, returns `""` |
| [MsgBox](msgbox.md) | `MsgBox(prompt[, buttons][, title])` | **stub** — prints, returns the first button |
| [Shell](shell.md) | `Shell(cmd[, windowstyle])` | start a program; **off by default** |
| [ShellWait](shellwait.md) | `ShellWait(cmd)` | wait and return the exit code (not VBA) |

## The three that lie (deliberately)

There is no screen, no keyboard, no speaker and — unless asked — no
process spawning. Those functions therefore **print what they would have
shown** and return a sane value:

| Function | Excel | Emulator |
|---|---|---|
| `MsgBox "hi"` | waits for a click | prints `[MsgBox] hi`, returns `vbOK` |
| `InputBox "name?"` | waits for typing | prints `[InputBox] name?`, returns `""` |
| `Beep` | beeps | prints nothing |
| `DoEvents` | pumps messages | prints nothing |
| `Shell "x"` | starts `x` | returns `0`, starts nothing (unless `--allow-shell`) |

This is the only way real macros can run unattended. It is **not** an
emulation of the dialog — anything that depends on the user's answer
cannot be tested through these calls.

## The traps, in one place

```
MsgBox("…", vbYesNo)        returns 6 (vbYes), NOT 1         fixed in 1.0.1
MsgBox(...) = True          WRONG — True is -1, vbYes is 6
InputBox(...)               always "" — nobody can type
InputBox(...)               is String, not Null
InputBox("p","t","dflt")    the default is ignored → ""
Environ("TEMP")             redirected to the sandbox
Environ(n)                  whole row "NAME=value", 1-based
Environ(n)                  skips cmd's fake "=C:" entries
Environ(i) in a For loop    worked only after the For-counter fix
Beep / DoEvents             do nothing here
Shell(...)                  returns 0 silently when disabled
Shell(...)                  Double, not Long
Shell(...)                  does NOT wait — race in a console
ShellWait("cmd /c exit 3")  returns 3, Err 0 (was 0 + Err 5)
ShellWait("no_such_prog")   returns 1, Err 0 — the exit code is the signal
ShellWait("")               returns 0 — cmd starts and does nothing
```

## Common idioms

```vba
' Path under the sandbox (works here and in Excel)
Dim p As String
p = Environ("TEMP") & "\scratch.txt"

' Guard against a missing variable
If Len(Environ("CONFIG_DIR")) > 0 Then
    configDir = Environ("CONFIG_DIR")
End If

' Walk the environment table (Microsoft's own example)
Dim i As Long, row As String
For i = 1 To 200
    row = Environ(i)
    If row = "" Then Exit For
    If Left(row, 5) = "PATH=" Then Debug.Print "PATH is row " & i
Next i

' Ask, and be explicit about the button
If MsgBox("Delete the file?", vbYesNo Or vbQuestion) = vbYes Then
    Kill path
End If

' Start a program without waiting
Dim pid As Double
pid = Shell("notepad.exe", vbNormalFocus)

' Run a build/check and read the result
If ShellWait("cmd /c build.bat") <> 0 Then
    Debug.Print "build failed"
End If
```

## Differences from Excel

| Feature | Emulator | Excel |
|---|---|---|
| `MsgBox` return | first button of the set | the button clicked |
| `MsgBox` title | not printed | shown |
| `InputBox` return | always `""` | the typed text |
| `InputBox` `default` | ignored | prefilled |
| `Beep` / `DoEvents` | no-op | beep / pump messages |
| `Environ("TEMP")` | the sandbox | the real `%TEMP%` |
| `Environ(n)` order | sorted by name | the OS order |
| `Shell` disabled | `0`, silent | starts the program |
| `Shell` failure | `0` (disabled) / exit code | raises an error |
| `Shell` return type | `Double` ✅ | Variant (Double) |
| `ShellWait` | exit code (`Long`) | does not exist |

## Fixed in 1.0.1 (misc group)

- **`MsgBox` returned `1` for every button set.** `If MsgBox("…",
  vbYesNo) = vbYes Then` was silently always `False`, so the whole "yes"
  branch never ran. Now returns `vbOK`/`vbAbort`/`vbYes`/`vbRetry` per
  the requested set.
- **`ShellWait` lost the exit code** (`0` + `Err 5`). The exit code *is*
  the result — `findstr`, `diff`, `exit 1` give non-zero for normal
  outcomes. Now returns it, `Err 0`.
- **`Shell` returned `Long`.** Excel returns Variant (Double); now
  `Double`, `VarType` 5.
- **`Environ(n)` (numeric form) did not exist** — always `""`, so
  Microsoft's own walk-the-table example never ran. Now returns the whole
  `"NAME=value"` row, 1-based, skipping cmd's fake `=C:` entries.
- **`For i = …` turned a `Dim i As Long` counter into a `Double`**, which
  made `Environ(i)` return `""` inside a loop while working outside it.
  A counter declared `Integer`/`Long`/`Byte` now stays integral.

## See also

- `03-sandbox.md` — why `Environ("TEMP")` is redirected
- `04-shell.md` — the full `Shell` / `ShellWait` security guide
- `constants/vb-msgbox.md` — the `vb*` numbers used above
- `_FIXED.md` — bugs 48–52
