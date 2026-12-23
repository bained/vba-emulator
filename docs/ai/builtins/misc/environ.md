# Environ

> `Environ({ envstring | number }) → String`

Value of an operating-system environment variable.

| | |
|---|---|
| **Returns** | `String` — the value, or `""` if the variable is not set |
| **Excel** | identical for the name form; `TEMP`/`TMP` are **redirected** here |
| **Emulator** | `src/interp.rs` — `"environ"` → `src/files.rs` — `environ` / `environ_at` |
| **Errors** | none — a missing variable is `""`, not an error |

## Example

```vba
Sub Main()
    Debug.Print Environ("USERNAME")
    Debug.Print "[" & Environ("NO_SUCH_VAR_XYZ") & "]"
    Debug.Print "case-insensitive=" & (Environ("username") = Environ("USERNAME"))
End Sub
```

```
<your Windows user name>
[]
case-insensitive=True
```

Also available (verified in the emulator, listed in order):
`ALLUSERSPROFILE`, `APPDATA`, `CARGO_TERM_COLOR`, … — whatever the
process has.

## The two forms

| Form | Returns |
|---|---|
| `Environ("NAME")` | the **value** only (`C:\Data`) |
| `Environ(n)` — a number | the whole row `"NAME=value"` at position **n** (1-based) |

Microsoft:

> *"If you specify number, the string occupying that numeric position in
> the environment-string table is returned. In this case, Environ
> returns all of the text, including envstring. If there is no
> environment string in the specified position, Environ returns a
> zero-length string."*

```vba
Sub Main()
    Dim i As Long, row As String
    For i = 1 To 200
        row = Environ(i)
        If row = "" Then Exit For
        If Left(row, 5) = "PATH=" Then Debug.Print "PATH is row " & i
    Next i
End Sub
```

- **1-based.** `Environ(0)` and negative numbers give `""`.
- The number is **rounded** to a whole number (Microsoft), so a `Double`
  counter works.
- Past the last row → `""`.

## Gotchas

- **`TEMP` and `TMP` are redirected to the sandbox** in the default
  mode. This is a deliberate deviation from Excel:

  ```vba
  Debug.Print Environ("TEMP")
  ' emulator: C:\Users\…\Temp\vba_sandbox
  ' Excel:    C:\Users\…\AppData\Local\Temp
  ```

  **Why:** real macros write scratch files with
  `Open Environ("TEMP") & "\x.txt" For Output`. If we returned the real
  `%TEMP%`, that path would be outside the sandbox and `Open` would be
  rejected with `Err 52`. Redirecting keeps such code working **and**
  contained. With `--sandbox off` the real value is returned.

- **`Environ("")` is `""`**, not an error.
- **Not case-sensitive on Windows.** `Environ("temp")` =
  `Environ("TEMP")`.
- **The name form does not include `NAME=`** — that is only the numeric
  form. Do not compare `Environ("PATH")` to `"PATH=…"`.
- **`Environ(n)` rows are sorted by name** in the emulator (the OS gives
  them in arbitrary order). Same set, stable order between calls — so a
  loop that reads rows 1, 2, 3 twice gets the same variables.
- **The numeric form skips cmd.exe's fake `=C:` entries.** `cmd` exposes
  pseudo-variables with an empty name (`=::=::\`); Excel does not show
  them, and neither does the emulator. Without this filter `Environ(1)`
  returned `=::=::\` and the Microsoft loop above stopped immediately.
- **`Environ(n)` past the end is `""`**, so the loop idiom
  `Do … Loop Until Environ(i) = ""` terminates.
- The environment **changes do not persist**: there is no `SetEnv`, and
  setting a Windows variable from VBA (`CreateObject("WScript.Shell")`)
  is not emulated.

## The `For`-counter detail (a real bug that was fixed)

Before the fix, `For i = 1 To 5` turned a `Dim i As Long` counter into a
`Double`, and `Environ(i)` inside the loop returned `""`:

```vba
Dim i As Long
For i = 1 To 3
    Debug.Print Environ(i)     ' was "", "", ""  → now three real rows
Next i
```

The root cause was in the interpreter, not in `Environ`: the loop
assigned `Float` to the counter regardless of its declared type. Now a
counter declared `Integer`/`Long`/`Byte` stays integral, as in VBA.
Recorded in `_FIXED.md` (bug 48).

## See also

- [CurDir](_all.md) — the working directory, also sandbox-aware
- `03-sandbox.md` — what the sandbox hides and why
- `_all.md` — the whole misc group
