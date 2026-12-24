# Limits — what does NOT work

> Read this before writing code for a user. The emulator is not Excel.
> Every claim below is verified against `vba-emulator 1.0.6`.
>
> §5b lists what used to be broken and now **works** — read that too,
> otherwise you will avoid features that are fine.

If a feature is in this file, do not use it. Write the VBA without it,
or tell the user the code must be adapted before it goes into Excel.

## 1. No Excel object model from the CLI

**`vba-emulator file.vba` has no workbook.** It loads VBA source only —
never a `.xlsm`. So in the normal CLI workflow there is no Excel at all.

What actually happens when code touches the Excel API:

| Code | Result | Why |
|---|---|---|
| `Range("A1")` | returns an **empty stub object** — no error | `Range` is a registered constructor (`objects.rs`) |
| `TypeName(Range("A1"))` | `"Object"` — **not** `"Range"` | the stub has no type name set |
| `Range("A1").Value` | **no error**, returns `Empty` | the stub has no property, so it falls through to Empty |
| `Range("A1").Address` | returns the argument text (`"A1"`) — looks right, means nothing | the stub echoes its constructor argument |
| `Range("A1").Name` | `Runtime error: object Range has no property 'Name'` | not a stored property |
| `Range("A1").Row` | `Runtime error: object Range has no property 'Row'` | same |
| `ActiveSheet`, `ActiveCell`, `ActiveWorkbook` | **stub objects** | listed in `objects.rs::GLOBALS` |
| `Worksheets("S")` | `Err 35 — unknown procedure` | not a constructor |
| `ThisWorkbook` | **no error** — returns `Empty` | falls through as an unknown name |
| `Application.ScreenUpdating = False` | **no error**, does nothing | assignment to an unresolved name |

The pattern: **reads silently return `Empty`, writes silently do
nothing.** Only a *method call* on the stub raises an error.

### ⚠️ The dangerous part: Excel code does not fail loudly

```
Set r = Range("A1")
Debug.Print "value=[" & r.Value & "]"     ' prints "value=[]" — no error!
Debug.Print "addr=[" & r.Address & "]"    ' prints "addr=[A1]" — plausible!
```

A macro that reads a worksheet appears to *work* and produces empty (or
plausible-looking) output. **This is the single most likely way to be
misled by this tool.**

**Rule: never let an AI "verify" Excel code with this emulator.** If the
code touches `Range`/`Cells`/`Sheets`, the emulator's silence proves
nothing. Only the pure-VBA part is actually tested.


### What does exist (Rust API, not CLI)

The library has a real `.xlsx` reader. `Interp::load_workbook(&bytes)`
enables:

| Member | Works when a workbook is loaded |
|---|---|
| `Range("A1").Value` / `.Value2` | reads the cell |
| `.Text` / `.Formula` | reads formatted text / formula |
| `.Address` / `.Name` | the range address |
| `.Rows.Count` / `.Columns.Count` | dimensions |
| `ws.Range("A1")`, `ws.Cells(1,1)` | sub-ranges |
| `.UsedRange` | used range |

This is used by the `tax_from_xlsx` and `formula_cache` examples.
**The CLI does not expose it.** If you need it, you are writing Rust,
not shell commands.

### Consequence

- Code copied from a recorded Excel macro will **not** run. Recorded
  macros are 90% `Range(...)` calls.
- There is no way to read a worksheet cell from the CLI. If the user
  needs data, export it to CSV and read the CSV with `Open`/`Line Input`.

## 2. No UI, no user interaction

| Feature | Status |
|---|---|
| `MsgBox "hi"` | **prints** `[MsgBox] hi` to stdout, returns `1` (vbOK). Never blocks. |
| `InputBox("prompt")` | **prints** `[InputBox] prompt`, returns `""`. Never blocks. |
| `UserForm` | not parsed — parse error |
| Console input | impossible; the emulator never reads stdin |
| File dialogs | no `GetOpenFileName`, no `FileDialog` |
| Progress bars, status bars | no |

**Only output channel: `Debug.Print`.** One line per call. A trailing `;`
suppresses the newline (VBA behaviour).


## 3. No other Office / Windows libraries

| Feature | Status |
|---|---|
| `CreateObject("Scripting.Dictionary")` | **works** — `Dictionary` is built in |
| `CreateObject("Scripting.FileSystemObject")` | **works** (subset: file I/O routed through the file table) |
| `CreateObject("WScript.Shell")` | no |
| `CreateObject("ADODB.*")` | no |
| `CreateObject("MSXML2.*")` | no |
| `CreateObject("VBScript.RegExp")` | no — **no regex at all** |
| `Declare Function ... Lib "kernel32"` | not parsed — parse error |
| `Declare Sub` | not parsed — parse error |
| `AddressOf` | not implemented |
| COM type libraries | no |

**No regex is a real limitation.** Code that uses `RegExp` for
validation must be rewritten with `InStr`, `Mid`, `Replace`, or a
manual character loop.

## 4. Not parsed (parse error — the file will not load)

| Feature | Result |
|---|---|
| `Declare Function` / `Declare Sub` | `Parse error: unexpected token in declaration` |
| `UserForm` / `.frm` files | not VBA source; cannot load |
| `Attribute VB_Name = "..."` | **works** (ignored, as in Excel) |
| `#If ... Then` (conditional compilation) | **works** for `VBA7`, `VBA6`, `Win64`, `Win32`, `Mac` |
| `Enum` | **works** |
| `Type ... End Type` (UDT) | **works** |
| `Property Get/Let/Set` | **works** |
| `Implements` | parsed, no effect |
| `Event` / `RaiseEvent` | parsed, no effect (no event consumers) |
| `WithEvents` | parsed, no effect |
| `Static` local variables | **works** |
| `Optional` parameters with defaults | **works** |
| `ParamArray` | **works** |
| Line continuation ` _` | **works** |
| Labels and `GoTo` | **works** |
| `On Error Resume Next` / `GoTo` | **works** |
| `GoSub` / `Return` | **works** |

## 5. Implemented differently from Excel

| Feature | Excel | Emulator | Why |
|---|---|---|---|
| Serial date 1900-01-01..1900-02-28 | 1..60 | **1..59** | Excel inherits the Lotus 1-2-3 bug (1900 treated as a leap year). We use the real Gregorian calendar. Dates from 1900-03-01 onward are **identical**. |
| `TypeName(2 + 3)` | `Integer` | **`Double`** | Arithmetic always widens. Affects type names only, never values. |
| `TypeName(Abs(-5))` | `Integer` | **`Double`** | Same reason. |
| `TypeName(CSng(1.5))` | `Single` | **`Double`** | No separate Single variant. Values are correct. |
| `Hex(-1&)` / `Oct(-1&)` | 32 bits (`FFFFFFFF`) | **16 bits** (`FFFF`) | No Integer/Long distinction by value. |
| `CInt("")` | `Err 13` | **`Err 1`** | The type-mismatch path is shared with `need_num`. |
| `Shell` with a missing program | raises `Err 53` | returns a **pid**; the failure surfaces later | The child starts, then fails. Use `ShellWait`. |
| `Shell` return value | task id | **process id** | Equivalent in practice. |
| `Shell` window style | 0..10 | accepted, **ignored** | No windows. |
| `Environ("TEMP")` in sandbox | real `%TEMP%` | the **sandbox** directory | Stops `Open Environ("TEMP") & "\x"` from failing with Err 52. |
| `CurDir()` in sandbox | current folder | the **sandbox** directory | Same reason. |
| `ChDir` in sandbox | changes directory | **no-op** | Allowing it would be an escape from the sandbox. |
| `MsgBox` with buttons | blocks, returns the pressed button | returns `1` | Nothing blocks. |

**No longer differences** (fixed in v1.0.1 — see `_FIXED.md`):
`Hex`/`Oct` now exist, `Val` parses `&H`/`&O`, `CInt`/`CLng`/`CByte`
overflow like Excel, `Sqr`/`Log` raise `Err 5`, `Exp` raises `Err 6`,
`CBool` parses strings, `&O17` literals parse.

## 5b. No longer limits — fixed in v1.0.4 / v1.0.5 / v1.0.6

These were **silent** wrong answers before v1.0.4 (a report printed `0`
with no error). They now match Excel, so **do use them**:

| Feature | Before | Now |
|---|---|---|
| `ByRef` parameter, whole variable (`b = n`, `s = tmp`) | caller kept the old value — **silently** | ✅ reaches the caller |
| `ReDim v(5)` on a `ByRef` Variant parameter | caller's array vanished (`IsArray` → `False`) | ✅ resizes the caller's array |
| `ByRef` on an array element (`AddOne a(2)`) | element unchanged | ✅ |
| `ByRef` on a class field (`AddOne c.Total`) | field unchanged | ✅ calls `Property Let` |
| `Set x = New MyClass` | `unsupported type (expected Collection/Dictionary)` | ✅ creates the instance |
| `Dim x As New MyClass` | `member_call on a non-object` | ✅ lazy instance on first use |
| class method calling a **module** function | `member_call on a non-object` | ✅ (one project, like Excel) |
| `Input$(n, #f)` / `Input(n, #f)` | `unknown procedure: Input$` | ✅ reads n characters |
| duplicate procedure names | last one won — **silently** | ✅ `Ambiguous name detected` (lint L12 too) |
| `Debug.Print` lines before a runtime error | lost by the CLI | ✅ printed before the error |
| several `.bas`/`.cls` files | one file only; concat by hand | ✅ `vba-emulator a.bas b.cls main.bas` or `--project dir/` |
| procedure argument on the CLI | `too many arguments` | ✅ `vba-emulator file.bas Proc arg1 arg2` |
| `Property Get X` + `Property Let X` (one name) | rejected as a **duplicate** — no read/write property could compile | ✅ one property with two accessors (v1.0.4) |
| bare `Sub` name on its own line, defined in **another module** | read as a variable → **the call never happened**, silently | ✅ it is a call (v1.0.4) |
| module variable written via a call **through another module** | write silently dropped — a test harness reported `0 PASS` with exit 0 | ✅ works (v1.0.4) |
| `--project <dir> <Procedure>` | `--project cannot be combined with file arguments` | ✅ runs that procedure (v1.0.4) |
| `--project` over a folder of `.vba` files | `no .bas/.cls files found` | ✅ `.bas`, `.cls` and `.vba` (v1.0.4) |
| `Dim`/`Const`/`Public`/`Private` **after** a procedure | `--lint` OK, the module **ran** — Excel refuses to compile it | ✅ lint **L1** (measured 2026-12-24) |
| call with **fewer arguments** than required parameters | missing argument became `Empty`; the error surfaced elsewhere or never | ✅ lint **L13** `Argument not optional` (measured 2026-12-24) |
| `Foo(b:=2)` — a **named** argument bound to its position | `2` was passed as the **first** argument (name dropped at parse) | ✅ it fills parameter `b` (measured 2026-12-24) |
| `Foo a, , c` — a blank position in the middle | the blank was dropped, `c` became the 2nd argument | ✅ `c` stays 3rd, blank is `Empty` (measured 2026-12-24) |

⚠️ **What `ByRef` does NOT reach**: a `ByVal` parameter (a copy, by design)
and an **expression** such as `AddOne n + 1` — there is no variable to
write back to, exactly as in Excel.

## 6. Absent entirely

- **No threading, no timers, no `OnTime`, no `OnKey`.**
- **No network.** No `WinHttp`, no `XMLHTTP`, no `Open` over HTTP.
- **No clipboard.** `Application.CutCopyMode` does not exist.
- **No printing.** `PrintOut` does not exist.
- **No email.** `Outlook` / `CDO` do not exist.
- **No charts, images or shapes.**
- **No `Sleep`.** A `Do ... Loop` busy-wait is the only delay, and it
  burns CPU.
- **`StrPtr`, `VarPtr`, `ObjPtr`** — not implemented.
- **`MacScript`** — no.

## 7. Sandbox restrictions (file access)

By default **all** file I/O is confined to `%TEMP%\vba_sandbox`:

| Operation | Default | `--sandbox off` |
|---|---|---|
| `Open "data.txt" For Input` | `%TEMP%\vba_sandbox\data.txt` | next to the `.vba` file |
| `Open "C:\Users\me\file.txt"` | **Err 52** — outside the sandbox | works |
| `Kill`, `MkDir`, `RmDir`, `FileCopy` | inside the sandbox only | anywhere |
| `Environ("TEMP")` | the sandbox path | the real `%TEMP%` |
| `CurDir()` | the sandbox path | the `.vba` file's folder |
| `ChDir "x"` | **no-op** | works |
| `Shell` / `ShellWait` | **returns 0**, starts nothing | still needs `--allow-shell` |

`--sandbox off` and `--allow-shell` are **independent flags** — full
file access does not grant process execution.

## 8. What to tell the user

When a request needs something from this page, say so **before**
writing code. Suggested wording:

> This will not run in the emulator, because it uses `Range`/`Cells`,
> which belong to the Excel object model. I can write it, but only the
> non-Excel part is testable here. Want me to split it into a pure-VBA
> core (testable now) plus a thin Excel wrapper (tested in Excel)?

That split — pure logic in one module, Excel glue in another — is the
single most useful pattern with this tool. See
[ai-workflow.md](ai-workflow.md).

