# ShellWait

> `ShellWait(pathname) → Long`

Runs an external program and **waits** for it to finish. Returns its
**exit code**.

| | |
|---|---|
| **Returns** | `Long` — the child process's exit code |
| **Excel** | **does not exist** — this is an emulator addition |
| **Emulator** | `src/interp.rs` — `"shellwait"` → `src/shell.rs::run_wait` |
| **Errors** | `Err 53` only if the command line cannot be started at all |

⚠️ **Disabled by default.** Without `--allow-shell` it returns `0` and
runs nothing, exactly like [Shell](shell.md).

## Why it exists

VBA's `Shell` is asynchronous. In Excel that is fine (the UI thread
keeps pumping); in a console it is a race:

```vba
Shell "cmd /c build.bat"
Debug.Print FileLen("out.txt")   ' ← the file may not exist yet
```

`ShellWait` closes that gap by blocking until the process exits. It is
**not** a VBA function, so a module that uses it cannot go back to
Excel unchanged — but a test harness can.

## Example

```vba
Sub Main()
    Dim code As Long
    code = ShellWait("cmd /c exit 0")
    Debug.Print "ok=" & code
    code = ShellWait("cmd /c exit 3")
    Debug.Print "failed=" & code
End Sub
```

With `--allow-shell`:

```
ok=0
failed=3
```

Without it:

```
ok=0
failed=0
```

## The exit code is a **value**, not an error

This is the important rule, and it was **wrong until 1.0.1**:

| Call | Before (bug) | Now |
|---|---|---|
| `ShellWait("cmd /c exit 0")` | `0`, `Err 0` | `0`, `Err 0` |
| `ShellWait("cmd /c exit 3")` | **`0`, `Err 5`** ← code lost | **`3`, `Err 0`** |
| `ShellWait("no_such_prog")` | `0`, `Err 5` | **`1`**, `Err 0` |

**Why the old behaviour was wrong:** `exit 1`, `diff`, `findstr`,
`robocopy` and friends return a **non-zero** code for a perfectly normal
result ("no match", "files differ", "copied 0 files"). Treating that as
an `Err` meant every caller had to wrap the call in
`On Error Resume Next` — and then the code was lost anyway. The
function's only purpose is to report that code.

So:

```vba
Select Case ShellWait("findstr /c:needle file.txt")
    Case 0: Debug.Print "found"
    Case 1: Debug.Print "not found"     ' normal outcome, not an error
    Case Else: Debug.Print "problem"
End Select
```

## Gotchas

- **`Err 53` means "could not start", nothing else.** An empty or
  malformed command line → `Err 53`. A program that ran and failed is a
  non-zero **return value**.
- **`cmd /c <missing>` gives `1`, not `Err 53`.** `cmd` itself starts
  fine and reports "not recognized" as exit code 1. If you need to know
  whether a program exists, check the code.
- **An empty command line returns `0`.** `cmd` starts and does nothing.
  (Measured; do not treat `""` as an error.)
- **It blocks.** A program that waits for input will hang the emulator —
  the child gets `Stdio::null()` for stdin, so most tools exit instead of
  waiting, but a generator that reads `CON` can still stall.
- **`--allow-shell` is required.** Without it, `0` for everything — same
  silent-zero rule as `Shell`.
- **Not valid in Excel.** If a module must run in both, put the call
  behind a `#If`/`Application` check or keep it in the test harness only.

## `Shell` vs `ShellWait`

| | [Shell](shell.md) | ShellWait |
|---|---|---|
| In VBA | yes | **no** |
| Waits | no | **yes** |
| Returns | Task ID (`Double`) | exit code (`Long`) |
| Missing program | not observable | exit code 1 |
| Use for | launching an app | build tools, checks, ordering |

## See also

- [Shell](shell.md) — the asynchronous, Excel-compatible one
- `04-shell.md` — the full security and usage guide
- `_all.md` — the whole misc group
