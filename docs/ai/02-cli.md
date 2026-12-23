# CLI reference

```
vba-emulator [options] <file.bas|file.cls>... [procedure [args...]]
vba-emulator --project <dir> [procedure [args...]]
vba-emulator --lint [--strict] <file...>
```

The first positional argument is the VBA source file. **Any further
argument that is an existing file** is loaded as another module of the
same project (`Attribute VB_Name` decides where one module ends and the
next begins). After the files, the next word is the procedure to run
(default `Main`), and everything after it is passed to that procedure as
`String` arguments.

Verified behaviour of `vba-emulator 1.0.2`.

## Options

| Flag | Effect |
|---|---|
| `--lint` | Parse and check only. **Never executes.** Accepts **several** files. |
| `--strict` | With `--lint`: also exit 1 on warnings (not just errors). |
| `--sandbox` | Confine file I/O to `%TEMP%\vba_sandbox` (this is the default). |
| `--sandbox <dir>` | Confine file I/O to `<dir>`. |
| `--sandbox off` | Full file system access. Accepts `none` too. |
| `--sandbox=<value>` | Same, as one token. |
| `--project <dir>` | Load every `.bas`/`.cls` in `<dir>` as one project. |
| `--project=<dir>` | Same, as one token. |
| `--allow-shell` | Let `Shell`/`ShellWait` actually start processes. |
| `--version`, `-V` | Print `vba-emulator 1.0.2` and exit 0. |
| `--help`, `-h` | Print usage and exit 0. |

`--sandbox` and `--allow-shell` are **independent**. File access does not
grant process execution; `--sandbox off` alone still leaves `Shell`
inert (it returns `0` and starts nothing).

Unknown options are an error (`unknown option: --foo`, exit 2).

## Several modules — like one VBAProject

```bash
vba-emulator src/modFx.bas src/CostBook.cls src/main.bas Main
vba-emulator --project src/                 # every .bas/.cls in src/
```

A `.cls` file (one that starts with `VERSION 1.0 CLASS`) becomes a **class
module**: `New CostBook` works, and its methods may call functions from the
`.bas` modules — exactly as inside Excel, where the whole project is one
unit. A file without `Attribute VB_Name` is loaded as a single standalone
module, so old single-file tests keep working.

## Procedure argument with its own arguments

```bash
$ vba-emulator tests.bas RunGroup csv 2024
a=csv b=2024
```

Each trailing argument arrives as a `String` (VBA has no CLI convention,
so this mirrors `Application.Run "Proc", "csv", "2024"`). This removes the
old `too many arguments` limitation and the need for one entry point per
test group.

## Running

```
$ vba-emulator hello.vba
Sum 1..10 = 55
```

Runs `Sub Main`. Every `Debug.Print` becomes one line of stdout.

```
$ vba-emulator hello.vba Factorial
720
```

Runs `Function Factorial` with no arguments. If the function returns a
value, it is printed after the `Debug.Print` output. `Empty` (the return
of a `Sub`) is not printed, so a `Sub` produces only its own output.

The procedure **must take no parameters** — there is no way to pass
arguments from the command line. A procedure with a required parameter
is still called, with the parameter missing, so it runs with the
type's zero value (`Factorial` above would return `1`, not `720`).

Wrap it instead:

```vba
Sub RunFactorial()
    Debug.Print Factorial(6)     ' 720
End Sub
```

```
$ vba-emulator app.vba RunFactorial
720
```


## Exit codes

| Code | Meaning |
|---|---|
| `0` | Success. With `--lint`: no errors (warnings allowed without `--strict`). |
| `1` | Parse error, runtime error, or lint errors. |
| `2` | Bad command line (no arguments, unknown option, too many positional arguments, unreadable file with `--lint`). |

Running with **no arguments at all** prints usage and exits `2`.

## Errors

Parse errors go to **stderr** and look like:

```
Parse error: [Lexer 3:14] unknown character: '@'
Parse error: [Parse 12:40] expected RParen, got Ident("Like")
```

The format is `[Phase line:column] message`. Phase is `Lexer` or `Parse`.
Runtime errors also go to stderr:

```
Runtime error: [Runtime] division by zero
Runtime error: [Runtime] 'a'(1): index 9 out of bounds (LBound=1, UBound=3)
Runtime error: [Runtime] unknown procedure/function/object: NoSuchThing
```

The exit code is `1` in both cases. **Nothing is printed to stdout when
the program fails to parse** — stdout stays empty, which makes
`if emulator file.vba > out.txt` a reliable success check combined with
`$?`.

## Lint mode

```
$ vba-emulator --lint good.vba
OK: no issues found

$ vba-emulator --lint bad.vba
ERROR L2 (line 12): undeclared variable `x` in `Main` (module has `Option Explicit`)
exit code 1
```

One line per issue: `SEVERITY CODE (line N): message`. See
[05-lint.md](05-lint.md) for the 11 rules.

`--lint` does **not execute** the file. It is safe on untrusted code —
no `Shell`, no file I/O, no side effects. Use it as the first check.

If parsing fails, lint cannot run the AST rules; you get:

```
ERROR PARSE: [Parse 5:9] unexpected token in expression: Op(Amp)
```

## Sandbox flags in practice

```
vba-emulator app.vba                # writes only to %TEMP%\vba_sandbox
vba-emulator --sandbox ./data app.vba
vba-emulator --sandbox=off app.vba  # full disk, starting dir = app.vba's folder
```

With `--sandbox off`, `Open "data.txt"` resolves **next to the `.vba`
file**, not to the current shell directory. This mirrors Excel, where
`CurDir` is the workbook's folder. See [03-sandbox.md](03-sandbox.md).

## Shell

```
vba-emulator --allow-shell app.vba
```

Without it, `Shell("cmd /c dir")` returns `0` and starts nothing.
`ShellWait` also returns `0`. See [04-shell.md](04-shell.md).

## Common invocations

| Goal | Command |
|---|---|
| Run the default entry point | `vba-emulator app.vba` |
| Run a specific function | `vba-emulator app.vba Compute` |
| Check without running | `vba-emulator --lint app.vba` |
| Fail CI on any warning | `vba-emulator --lint --strict app.vba` |
| Test file I/O on real files | `vba-emulator --sandbox off app.vba` |
| Run an external program | `vba-emulator --sandbox off --allow-shell app.vba` |
| Diff output against Excel | `vba-emulator app.vba > actual.txt` then `diff` |
