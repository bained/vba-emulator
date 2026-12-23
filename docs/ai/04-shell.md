# Shell — running external programs

> **Off by default.** Without `--allow-shell`, `Shell` and `ShellWait`
> return `0` and start nothing.

| | |
|---|---|
| **`Shell`** | asynchronous, returns `Double` (a task id / PID) |
| **`ShellWait`** | waits, returns `Long` (the exit code) — **not a VBA function** |
| **Default** | both inert: return `0`, run nothing |
| **Enable** | `--allow-shell` |

## Example

```vba
Sub Main()
    Dim pid As Double
    pid = Shell("cmd /c exit 0")
    Debug.Print "type=" & TypeName(pid)
    Debug.Print "started=" & (pid > 0)

    Debug.Print "wait0=" & ShellWait("cmd /c exit 0")
    Debug.Print "wait3=" & ShellWait("cmd /c exit 3")
End Sub
```

Without `--allow-shell`:

```
type=Double
started=False
wait0=0
wait3=0
```

With `--allow-shell`:

```
type=Double
started=True
wait0=0
wait3=3
```

## The two flags are independent

| Flags | File I/O | `Shell` |
|---|---|---|
| *(none)* | sandbox only | **inert (0)** |
| `--allow-shell` | sandbox only | **runs** |
| `--sandbox off` | full disk | **inert (0)** |
| `--sandbox off --allow-shell` | full disk | **runs** |

Reading files and starting processes are **different risks**, so they are
**different flags**. `--sandbox off` does not grant process execution.

## Why off by default

A recorded macro that does `Shell "cmd /c rd /s /q C:\data"` is one line
away from destroying a machine. Running macros from other people is the
normal use of this tool, so the risky capability is opt-in and explicit.

When it is disabled the call is a **silent `0`**, not an error:

```vba
If Shell("notepad.exe") > 0 Then ...     ' simply does not run
```

That is deliberate: `If Shell(x) = 0 Then` is a common idiom, and turning
it into a runtime error would abort a test run over a feature the machine
was not asked to grant.

## `Shell` vs `ShellWait`

| | `Shell` | `ShellWait` |
|---|---|---|
| In VBA | yes | **no** — emulator addition |
| Waits | no | **yes** |
| Returns | task id / PID (`Double`) | exit code (`Long`) |
| Disabled | `0` | `0` |
| Use for | launching an app | build tools, checks, ordering |

`Shell` is asynchronous, which in a console is a race:

```vba
Shell "cmd /c build.bat"
Debug.Print FileLen("out.txt")     ' ← may not exist yet
```

`ShellWait` closes that gap.

### The exit code is a **value**, not an error

| Call (`--allow-shell`) | Result |
|---|---|
| `ShellWait("cmd /c exit 0")` | `0`, `Err 0` |
| `ShellWait("cmd /c exit 3")` | **`3`**, `Err 0` |
| `ShellWait("no_such_prog")` | `1` (`cmd`'s own code), `Err 0` |
| `ShellWait("")` | `0` (`cmd` starts and does nothing) |

`findstr`, `diff`, `robocopy` and `exit 1` return non-zero for perfectly
normal outcomes ("no match", "files differ"). Treating that as an `Err`
would force every caller into `On Error Resume Next` — and then lose the
code anyway. `Err 53` is reserved for "the command line could not start".

## Gotchas

- 🔴 **`Shell` is the only place the emulator runs foreign code.** All
  process spawning lives in one module (`src/shell.rs`) and is off by
  default. Do not enable it for untrusted code.
- **The task id is the PID here.** Excel returns an internal handle that is
  neither a PID nor an `HWND`. Real code only checks `> 0`.
- **`Shell` returns `Double`, not `Long`.** Microsoft: *"returns a Variant
  (Double) representing the program's task ID"*.
- **`windowstyle` is accepted and ignored** (`vbHide`, `vbNormalFocus`, …).
  The emulator is a console process; there is no window to style.
- **The working directory is `CurDir`** — the sandbox, or the `.vba`
  file's folder with `--sandbox off`. So `ShellWait "cmd /c type x.txt"`
  finds `x.txt` where the macro expects it.
- **The argument is a command line, not one argument.** It is passed
  through as-is: `Shell "cmd /c dir /b"` works — do not wrap the whole
  thing in extra quotes.
- **Child stdin is `/dev/null`.** A program that waits for input gets EOF
  instead of hanging the emulator.
- **No timeout.** A long-running `ShellWait` blocks until the process
  exits.

## A missing program is not `Err 53`

```
ShellWait("no_such_program_xyz")   →  1
```

`cmd` itself starts fine and reports "not recognized" as **exit code 1**.
Only a command line that cannot be started at all raises `Err 53`.

## See also

- [Shell](builtins/misc/shell.md) · [ShellWait](builtins/misc/shellwait.md) — the function pages
- [03-sandbox.md](03-sandbox.md) — file access is a separate flag
- [02-cli.md](02-cli.md) — `--allow-shell` in context
- [limits.md](limits.md) §6 — no network, no timers, no clipboard
