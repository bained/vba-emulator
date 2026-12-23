# Shell

> `Shell(pathname[, windowstyle]) → Variant (Double)`

Starts an external program. **Asynchronous** — it does not wait.

| | |
|---|---|
| **Returns** | `Double` — a Task ID, or `0` when shell is disabled |
| **Excel** | `Double` Task ID; raises an error if the program cannot start |
| **Emulator** | `src/interp.rs` — `"shell"` → `src/shell.rs::run_async` |
| **Errors** | `Err 53` if the command cannot be started at all |

⚠️ **Disabled by default.** Without `--allow-shell` (or
`Interp::allow_shell()`), `Shell` returns `0` and runs **nothing**.

## Example

```vba
Sub Main()
    Dim pid As Double
    pid = Shell("cmd /c exit 0")
    Debug.Print "type=" & TypeName(pid)
    If pid > 0 Then Debug.Print "started"
End Sub
```

Without `--allow-shell`:

```
type=Double
```

With `--allow-shell`:

```
type=Double
started
```

## What is verified in the emulator

| Behaviour | Value |
|---|---|
| Return type | **`Double`** — `TypeName` is `Double`, `VarType` 5 (Excel: Variant (Double)) |
| Disabled (default) | returns `0`, runs nothing, **no error** |
| Empty command string | returns `0` |
| Enabled, valid command | returns a **positive PID** |
| Does it wait? | **No** — verified by timing: the call returns in milliseconds |
| `windowstyle` | accepted and **ignored** (`vbHide`, `vbNormalFocus`, …) |
| Working directory | the current directory of the file table (`CurDir`) |

## Gotchas

- 🔴 **`Shell` is the only place the emulator runs foreign code.**
  Everything dangerous is in one file (`src/shell.rs`) and is **off by
  default**. A macro under test cannot start programs unless the person
  running it asked for that. Do not enable it for untrusted code.
- **`Shell` does not wait.** This is Excel's behaviour and it bites in a
  console: the next statement runs before the program finishes.
  ```vba
  Shell "cmd /c build.bat"     ' returns at once
  Debug.Print FileLen("out.txt")   ' ← may not exist yet!
  ```
  Use [ShellWait](shellwait.md) when order matters.
- **The Task ID is the PID here.** Excel returns an internal handle that
  is neither a PID nor an `HWND`. Real code only checks `> 0`, so this is
  safe — but do not compare it to a specific number.
- **Disabled ≠ failed.** Excel raises an error when a program cannot
  start; here, with shell disabled, you get a **silent `0`** so that
  `If Shell(x) = 0 Then` (a very common idiom) does not abort a test run.
  That is a deliberate difference — check `--allow-shell` if a macro
  "does nothing".
- **A missing program is not `Err 53` for `cmd /c …`.** `cmd` starts
  fine and reports the failure by **exit code 1**; with the async `Shell`
  you never see it. Only [ShellWait](shellwait.md) can observe it.
- **`windowstyle` does nothing.** The emulator is a console process; the
  child window does not depend on it. It is accepted so
  `Shell "x", vbHide` does not fail.
- **Quoting:** the argument is a **command line**, passed through as-is
  (not one quoted argument). `Shell "cmd /c dir /b"` works; do not add
  your own quotes around the whole thing.

## Security model

| Layer | What it does |
|---|---|
| Off by default | `--allow-shell` is required |
| One module | all process spawning lives in `src/shell.rs` |
| No stdin | child processes get `Stdio::null()` — they cannot block on input |
| Working dir | the child inherits `CurDir`, so relative paths behave |

## See also

- [ShellWait](shellwait.md) — the waiting variant (not a VBA function)
- `04-shell.md` — the full security and usage guide
- `_all.md` — the whole misc group
