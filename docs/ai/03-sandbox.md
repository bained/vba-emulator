# Sandbox — file access

> By default **every file operation stays inside `%TEMP%\vba_sandbox`.**
> VBA code cannot touch a user's files unless you explicitly allow it.

| | |
|---|---|
| **Default** | `%TEMP%\vba_sandbox` |
| **Change it** | `--sandbox <dir>` / `--sandbox=<dir>` |
| **Disable it** | `--sandbox off` (or `none`) |
| **Independent of** | `--allow-shell` (see [04-shell.md](04-shell.md)) |

## Example

```vba
Sub Main()
    Debug.Print "curdir=[" & CurDir & "]"
    Debug.Print "temp=[" & Environ("TEMP") & "]"

    Open "inside.txt" For Output As #1
    Print #1, "x"
    Close #1

    Debug.Print "dir_inside=[" & Dir("inside.txt") & "]"
    Debug.Print "flen_inside=" & FileLen("inside.txt")
End Sub
```

```
curdir=[C:\Users\…\Temp\vba_sandbox]
temp=[C:\Users\…\Temp\vba_sandbox]
dir_inside=[inside.txt]
flen_inside=3
```

`CurDir` and `Environ("TEMP")` both return the sandbox, so code built
around `Environ("TEMP") & "\file.txt"` works **and** stays contained.

## What each operation does

| Operation | Sandbox (default) | `--sandbox off` |
|---|---|---|
| `Open "data.txt" For Input` | `%TEMP%\vba_sandbox\data.txt` | next to the `.vba` file |
| `Open "C:\Users\me\f.txt"` | **`Err 52`** (outside the sandbox) | works |
| `Kill`, `MkDir`, `RmDir`, `FileCopy` | inside the sandbox only | anywhere |
| `FileLen`, `FileDateTime`, `GetAttr` | inside the sandbox only | anywhere |
| `Dir` | inside the sandbox only | anywhere |
| `Environ("TEMP")` / `Environ("TMP")` | the **sandbox** path | the real `%TEMP%` |
| `Environ(other)` | the real value | the real value |
| `CurDir()` | the **sandbox** path | the `.vba` file's folder |
| `ChDir "x"` | **no-op** | works |
| `Shell` / `ShellWait` | returns `0` (needs `--allow-shell` too) | still needs `--allow-shell` |

## Gotchas

- 🔴 **An escape attempt is `Err 52`, not a crash.** `Open "C:\Windows\win.ini"
  For Input` gives `Err 52` (*Bad file name or number*) — measured. It does
  not silently truncate the path and it does not read the file.

- ⚠️ **`ChDir` is a no-op in the sandbox.** Measured:
  ```vba
  before = CurDir
  ChDir "C:\Windows"
  Debug.Print (CurDir = before)     ' True
  ```
  Allowing it would be an escape from the sandbox. With `--sandbox off`
  it works and a missing directory raises `Err 76`.

- ⚠️ **`Environ("TEMP")` is redirected — the one deliberate lie.** In
  Excel it is the real `%TEMP%`. Here it is the sandbox, so that
  `Open Environ("TEMP") & "\scratch.txt"` keeps working instead of dying
  with `Err 52`. `Environ("TMP")` is redirected the same way.
  Every **other** variable is passed through unchanged.

- ⚠️ **`CurDir` is the sandbox, not the shell's directory.** You may have
  started the emulator from `D:\projects`, but `CurDir` reports the
  sandbox. Relative paths resolve against the sandbox.

- **`Dir` does not list folders** — `MkDir "sub1"` then `Dir("sub1")` gives
  `""`. See [builtins/files/dir.md](builtins/files/dir.md).

- **The sandbox is created on start.** A missing directory is not an
  error; it is created with `create_dir_all`.

- **Cleanup is your job.** Files written by a previous run stay there, so
  `Dir` and `FileLen` can see them. That is why the doc examples that
  verify `Dir` output use a **fresh** `--sandbox <dir>`.

## `--sandbox off` — for real applications

```
vba-emulator --sandbox off app.vba
```

Full file system access. Two things change:

1. **Relative paths resolve next to the `.vba` file**, not to the current
   shell directory. This mirrors Excel, where `CurDir` is the workbook's
   folder, so `Open "data.txt"` finds the file you put beside the macro.
2. **`Environ("TEMP")` and `CurDir` become real.** No redirect, no lie —
   otherwise an application that writes to `Environ("TEMP")` would
   silently write somewhere else.

⚠️ **This is disabling a protection.** The code under test can delete,
overwrite and read every file the process can reach. Use it only for code
you trust. The flag name is explicit so it can never happen by accident.

## Why a sandbox at all

VBA has unrestricted file access. A recorded macro that does
`Kill "C:\*.*"` would do exactly that. The emulator's job is to run
untrusted macros from users, so the default is containment.

The cost is one redirect (`TEMP`) and one no-op (`ChDir`). Both are
documented above, and both disappear with `--sandbox off`.

## Rust API

The same three modes are available programmatically, which is what the
tests use:

```rust
use vba_emulator::Interp;

let mut i = Interp::new();                       // %TEMP%\vba_sandbox
let mut i = Interp::with_sandbox("./data");      // a chosen directory
let mut i = Interp::unrestricted("./app");       // full access, cwd = ./app
```

`Interp::files.is_restricted()` reports which mode is active.

## See also

- [02-cli.md](02-cli.md) — the flags in context
- [04-shell.md](04-shell.md) — process execution is a **separate** decision
- [builtins/files/_all.md](builtins/files/_all.md) — `Open`, `Kill`, `Dir`, errors
- [limits.md](limits.md) §7 — the same table from the "what is missing" side
