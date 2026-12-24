# vba-emulator

A minimal **VBA interpreter written in Rust** for testing algorithm-style VBA code **without Excel**.

The goal: write clean VBA that also runs in the real Excel VBA editor, but test it
automatically from Rust on CI or locally.

📖 **[Documentation](https://bained.github.io/vba-emulator/)** ·
🎓 **[Tutorial](https://bained.github.io/vba-emulator/tutorial.html)** ·
🤖 **[AI docs](https://bained.github.io/vba-emulator/ai/)** ·
📦 **[Download v1.0.5](https://github.com/bained/vba-emulator/releases/latest)**

> 🤖 **Using an AI to write VBA?** This repo ships **[132 Markdown files
> written for AI assistants](docs/ai/)** — one page per function, every
> constant, every lint rule, and the complete list of what does *not*
> work. **Browse them as a website:
> [bained.github.io/vba-emulator/ai](https://bained.github.io/vba-emulator/ai/)**
> — or start at **[`docs/ai/llms.txt`](docs/ai/llms.txt)**, or grab
> **[everything in one file](docs/ai/llms-full.txt)** if your chat cannot
> fetch links. Fingerprint files for agents:
> [`AGENTS.md`](AGENTS.md) · [`CLAUDE.md`](CLAUDE.md).

> 🇧🇬 **На български:** [`README_BG.md`](README_BG.md) — по-подробната версия с всички измерени детайли.

---

## Why

VBA code is usually tested by opening Excel and clicking a button. That does not
scale: no CI, no regression tests, no refactoring safety net.

This project parses and **executes** real `.bas` / `.cls` modules, so an algorithm
can be covered by ordinary Rust tests:

```rust
use vba_emulator::{Interp, VbaValue};

let mut interp = Interp::new();
interp.load(r#"
Function Factorial(n As Long) As Long
    If n <= 1 Then Factorial = 1 Else Factorial = n * Factorial(n - 1)
End Function
"#).unwrap();
assert_eq!(interp.call("Factorial", &[VbaValue::Int(6)]).unwrap().as_int(), Some(720));
```

Behaviour is **measured against real Excel 16.0**, not guessed. Where the emulator
and Excel disagree, that is a bug in the emulator — and the measurement is
recorded in the source next to the code.

---

## Features

| Area | What works |
|---|---|
| **Core** | `Sub`/`Function`/`Property`, `Dim`, `Let`/`Set`, `If/ElseIf/Else`, `For To Step`, `For Each`, `Do While/Until`, `While … Wend`, `Exit`, `Debug.Print`, `Debug.Assert` |
| **`Select Case`** | `Case 1, 2, 3`, `Case 1 To 5`, `Case Is > x`, `Case Else`, Enum members |
| **`With … End With`** | `.prop = value`, `.Method args`, `.Cells(1,1).Value = x`, `With <expression>` |
| **`Type … End Type` (UDT)** | instances, nested UDTs, fixed-length strings |
| **`Enum … End Enum`** | values as constants (`Color.Red`), constant expressions (`A = 1 + 2`) |
| **Classes (`.cls`)** | `Property Get/Let/Set`, `Me`, `Class_Initialize`, `Set x = New MyClass`, `Dim x As New MyClass` (lazy), a class method calling **module** functions, several modules loaded as **one project** (`vba-emulator a.bas b.cls main.bas` or `--project dir/`) |
| **`ByRef` (reference semantics)** | a parameter without a modifier writes back to the caller — plain variable, array element (`a(2)`), class field (`obj.Prop` via `Property Let`). `ByVal` and expressions stay copies |
| **`Scripting.Dictionary`** | `.Add`, `.Item`, `.Exists`, `.Count`, `.Remove`, `.Keys`, `.Items`, **write by key** (`d(k) = v`, `Set d(k) = obj`, nested `d(k1)(k2) = v`) |
| **`VBA.Collection`** | 1-based `.Item(index_or_key)`, `.Add item, key`, `.Remove`, `.Count` |
| **Arrays** | 1D/2D, `ReDim [Preserve]`, `LBound`/`UBound` with dimension, `Split`, `Array`, `Keys`, `Items` |
| **`On Error` / `Err`** | `GoTo <label>`, `Resume Next`, `GoTo 0`, `Err.Number`/`.Description`/`.Source`/`.Raise`, per-procedure handlers |
| **`Date` type** | OLE serial (days from 1899-12-30). `Now`, `Date`, `Time`, `DateAdd`, `DateDiff`, `DateSerial`, `Weekday`, `Format` with date tokens (`yyyy-mm-dd`, `hh:nn:ss`, `dddd`, `AM/PM`), `Date + n` → `Date`, `Date - Date` → days |
| **File I/O** | `Open For Input/Output/Append/Binary`, `Print #`, `Write #`, `Line Input #`, `Input #`, `Input$`, `Get #`, `Put #`, `Seek`, `EOF`, `LOF`, `Loc`, `FreeFile`, `Dir`, `FileLen`, `Kill`, `FileCopy`, `MkDir`, `RmDir` |
| **`Like`** | `*`, `?`, `#` (digit), `[abc]`, `[a-z]`, `[!abc]` — `Option Compare Binary`, case-sensitive |
| **Literals** | hex `&HD8F0D8` (32-bit Long, `&HFFFFFFFF` = `-1`), type suffixes `100#` / `1.5#` / `5!` / `7@` |
| **Strings (20+)** | `Len`, `Left`, `Right`, `Mid`, `Trim*`, `UCase`, `LCase`, `Chr`, `Asc`, `Replace`, `Split`, `Join`, `InStr`, `InStrRev`, `String`, `Space`, `StrReverse`, `StrComp` |
| **Numbers (21)** | `Abs`, `Int`, `Fix`, `Sqr`, `Round`, `Sgn`, `Log`, `Exp`, `Sin`, `Cos`, `Tan`, `Atn`, `Rnd`, `CInt`, `CLng`, `CDbl`, `CStr`, `Val` |
| **`.xlsm` inspection** | Reads the OLE/CFB container and the MS-OVBA compressed module stream, **with no external crates**. Correct codepage per `PROJECTCODEPAGE` (CP1250–1258, CP874) |
| **Excel `.xlsx`** | Real workbooks: `Worksheets`/`Range`/`Cells`, `.Value`/`.Text`/`.Formula`, write, 2D range arrays, `UsedRange`, formula caching |
| **VBA semantics** | `True = -1`, `Empty + 0 = 0`, `Null` propagates, banker's rounding for `CInt`, `\` truncates toward zero, `Mod` keeps the dividend's sign |

---

## `--lint` — check before you paste into Excel

Every rule started as a real Excel error. The lint runs **before** you inject the
code into a workbook:

```
ERROR L1 (line 15): `Type`/`Enum` after the first procedure (line 6).
                    Excel says "Only comments may appear after End Sub".
ERROR L2: undeclared variable `x` in `BadCode` (module has `Option Explicit`)
ERROR L3 (line 9): division by zero with LITERALS is a compile-time error in Excel
ERROR L4: `n = 40000` with `Dim n As Integer` — does not fit a 16-bit Integer
```

| ID | Rule | What Excel says |
|----|------|-----------------|
| **L1** | `Type`/`Enum` after a procedure | `Only comments may appear after End Sub` |
| **L2** | Undeclared variable with `Option Explicit` | `Variable not defined` |
| **L3** | `1 / 0` with literals | `Division by zero` — **compile-time** |
| **L4** | `Dim n As Integer` with a literal outside ±32768 | `Constant expression not representable` |
| **L5** | `Public Type` in a `.bas` | runtime `0x800A9C68` over COM |
| **L6** | `Resume` without `On Error` | `Resume without error` |
| **L7** | Missing `Option Explicit` | warning (does not block) |
| **L8** | `Public Enum` in a `.bas` | **HANGS** on COM `Application.Run` |
| **L9** | `Print #f, "A", "B"` (comma between arguments) | `Compile error` |
| **L10** | `Print #f` with no arguments | `Compile error` |
| **L11** | `Len(42)` — `Len` with a numeric literal | `Compile error` |
| **L12** | the same procedure name twice with the same kind | `Ambiguous name detected` |
| **L13** | a call that leaves a **required** parameter without a value | `Argument not optional` |

**L8 was measured in real Excel:** a `.bas` with `Public Enum` makes Excel open a
VBE dialog and COM `Run` hangs for 45+ seconds. Worse than an error — there is no
message, it just hangs.

**L2 is deliberately conservative.** It knows about VBA/Excel implicit names
(`Err`, `Application`, `ThisWorkbook`, `Cells`…), about other procedures in the
module (recursion), and about UserForm control naming (`tbXxx`, `cbXxx`,
`lstXxx`…). Without that it produced 200+ false positives on a real project.

---

## AI documentation — for assistants, not for browsing

`docs/ai/` is a **machine-oriented copy of the documentation**: 132
Markdown files, one per topic, written so that an AI assistant can fetch
exactly the page it needs instead of guessing.

**Browse it as a website:**
**[bained.github.io/vba-emulator/ai](https://bained.github.io/vba-emulator/ai/)**
— a client-side viewer that renders these same `.md` files with the same
Markdown engine GitHub uses. No conversion step, no build: the files in
`docs/ai/` *are* the site.

This exists because VBA is the language models are *most* confidently
wrong about. Every page records what this binary actually does, measured
against real Excel — including the behaviours that will silently mislead
you:

```vba
Dim r As Range
Set r = Range("A1")
Debug.Print "[" & r.Value & "]"     ' prints [] — no error, no warning
```

**Start at [`docs/ai/llms.txt`](docs/ai/llms.txt)** — a map of all 103
builtin functions, 127 constants, the statements, the operators and the
12 lint rules, one line each, with absolute URLs so the links work over
plain HTTP.

| Page | What it answers |
|---|---|
| [`llms.txt`](docs/ai/llms.txt) | the map of everything |
| [`limits.md`](docs/ai/limits.md) | 🔴 **what does NOT work** — read before writing code |
| [`ai-workflow.md`](docs/ai/ai-workflow.md) | prompting patterns that produce correct macros |
| [`00-overview.md`](docs/ai/00-overview.md) | what the tool is, in two minutes |
| [`02-cli.md`](docs/ai/02-cli.md) | every flag, every exit code |
| [`03-sandbox.md`](docs/ai/03-sandbox.md) · [`04-shell.md`](docs/ai/04-shell.md) | file access and process execution |
| [`05-lint.md`](docs/ai/05-lint.md) · [`06-objects.md`](docs/ai/06-objects.md) | the 11 rules; Collection, Dictionary, classes |
| [`builtins/`](docs/ai/builtins/) | one page per function, grouped by topic, each with `_all.md` |
| [`constants/`](docs/ai/constants/) · [`syntax/`](docs/ai/syntax/) | exact values; statements, operators, keywords |
| [`examples/`](docs/ai/examples/) | complete programs, every output verified |
| [`_FIXED.md`](docs/ai/_FIXED.md) | every bug found this way, with the measurement |

**Every code sample in `docs/ai/` was executed** against the binary and
its output captured, so the documentation cannot show code that does not
work. A test (`tests/readme_examples.rs`, `tests/doc_bugs.rs`) fails if a
documented example drifts from the binary.

### Agent entry points

| File | For |
|---|---|
| [`AGENTS.md`](AGENTS.md) | the cross-vendor convention — Claude, Codex, Cursor, Gemini, Copilot |
| [`CLAUDE.md`](CLAUDE.md) | Claude Code reads this directly |
| [`docs/ai/llms.txt`](docs/ai/llms.txt) | the [llms.txt](https://llmstxt.org/) standard |

Point an assistant at `AGENTS.md` or `docs/ai/llms.txt` and it has the
whole language, the measured quirks and the "do not use this" list.

---

## Install and run

**New to this?** [`docs/tutorial.html`](docs/tutorial.html) walks through
everything below step by step, from your first file to pasting it into Excel.
The same page is online at
**[bained.github.io/vba-emulator](https://bained.github.io/vba-emulator/tutorial.html)**.

### Download the binary (no Rust needed)

Grab the ZIP from the [latest release](https://github.com/bained/vba-emulator/releases/latest):

```bash
# 1. download vba-emulator-1.0.5-windows-x86_64.zip from the release page
# 2. unzip it anywhere
# 3. run it
vba-emulator.exe --version
vba-emulator.exe examples/01-basics/hello.vba
```

The ZIP contains the binary, this README, the HTML reference and every example,
so it works offline and needs no installation. Verify the download first:

```bash
sha256sum -c vba-emulator-1.0.5-windows-x86_64.zip.sha256
```

Windows binaries are published for each release. Linux and macOS builds are
currently only from source:

### Build from source

```bash
git clone https://github.com/bained/vba-emulator.git
cd vba-emulator
cargo build --release
# binary at target/release/vba-emulator (or .exe on Windows)
```

```bash
# run a file (procedure defaults to Main)
vba-emulator examples/01-basics/hello.vba
vba-emulator examples/01-basics/hello.vba FizzBuzz

# let a program read and write real files (standalone apps)
vba-emulator --sandbox off app.vba Main

# let a program start external processes (Shell) — off by default
vba-emulator --allow-shell app.vba Main

# lint without executing — catches what Excel would refuse to compile
vba-emulator --lint Module1.bas
vba-emulator --lint --strict Module1.bas   # exit 1 on warnings too

# inspect a real workbook
cargo run --example inspect_vba -- xl/vbaProject.bin
cargo run --example dump_xlsm -- book.xlsm --extract-all ./modules
```

### Inspecting a real `.xlsm`

An `.xlsm` is a ZIP with `xl/vbaProject.bin` (an OLE compound file) inside.
No extra tools needed — PowerShell can unzip it:

```powershell
Copy-Item 'book.xlsm' 'book.zip'
Expand-Archive -Force 'book.zip' -DestinationPath '_xlsm'
cargo run --example inspect_vba -- "_xlsm/xl/vbaProject.bin"
```

### As a library

```rust
use vba_emulator::{Interp, VbaValue};

let mut interp = Interp::new();          // sandboxed: %TEMP%\vba_sandbox
interp.load(source)?;
let result = interp.call("Factorial", &[VbaValue::Int(6)])?;
assert_eq!(result.as_int(), Some(720));

for line in interp.output.borrow().lines.iter() {
    println!("{}", line);
}
```

If the program must touch real files, choose the file access explicitly:

```rust
let mut interp = Interp::with_sandbox("./data");   // confined to ./data
let mut interp = Interp::unrestricted("./data");   // full access, start in ./data
```

`Shell` is a separate decision from file access:

```rust
let mut interp = Interp::unrestricted("./data").allow_shell();
```

---

## Architecture

The codebase is small and avoids hard-coded special cases. Extending it means
adding **table rows**, not `if` branches:

| To add | Where |
|---|---|
| A keyword | `Keyword` enum + `KEYWORDS` table (`src/lexer.rs`) — 2 lines |
| An operator | `Op` enum + `OP_TOKENS` (lexer) + `peek_binop` precedence (parser) |
| A statement | one match arm in `parse_stmt` + one in `Interp::exec_stmt` |
| A builtin function | `REGISTRY` table (`src/builtins.rs`) — 1 line |
| A COM object | `COM_OBJECTS` table (`src/objects.rs`) — 1 line |
| A codepage | one `const` + one row in `CODECS` (`src/extract/codepage.rs`) |

```
src/
├── lexer.rs        tokens (keywords/operators are data tables)
├── parser.rs       recursive descent → AST; VBA precedence
├── ast.rs          Expr / Stmt / ProcedureDef / Module
├── interp.rs       tree-walking interpreter
├── value.rs        VbaValue (+ 1D/2D array storage)
├── builtins.rs     pure functions (Len, Mid, CStr, …)
├── objects.rs      COM object registry (Dictionary, Collection, RegExp)
├── files.rs        Open/Print #/Input # — sandboxed
├── lint.rs         L1–L13 rules (each one is a real Excel error)
├── error.rs        one error type for everything, with position
├── env.rs          scopes
├── date.rs         OLE date serial
├── excel/          real .xlsx reading + object model
└── extract/        .xlsm → VBA modules (CFB + MS-OVBA decompressor + codepages)
```

**Design rule:** when the emulator and Excel disagree, **Excel wins**, and the
measurement is written into the source next to the code.

---

## Sandboxing

By default all file I/O goes through `%TEMP%\vba_sandbox`. An absolute path
outside it is an error. This means VBA code under test **cannot touch the user's
files** — important when you run modules from an untrusted source.

```bash
vba-emulator app.vba Main               # sandboxed (default)
vba-emulator --sandbox ./data app.vba   # confined to ./data
vba-emulator --sandbox off app.vba      # full file system access
```

`--sandbox off` is what you need to **develop a standalone application** with
this runtime instead of Excel: a relative `Open "data.csv"` then resolves next to
the `.vba` file, `ChDir`/`CurDir` work as they do in Excel, and
`Environ("TEMP")` returns the real `%TEMP%`.

⚠️ It also removes the protection: the code can read, overwrite and delete any
file your account can reach. Use it only for code you trust.

Full details, including what changes in each mode and a worked standalone
example, are in the HTML reference — see
[`docs/index.html`](docs/index.html), section **Sandbox modes**.

---

## Running programs

`Shell` is **off by default**. Without the flag it returns `0` and starts
nothing, so a tested macro cannot touch the machine. To let it run programs:

```bash
vba-emulator --allow-shell app.vba Main
```

```vba
Sub Demo()
    Dim id As Long
    id = Shell("cmd /c dir /b", vbHide)   ' task id, or 0
    ShellWait "cmd /c exit 0"             ' waits; non-zero exit -> Err 5
End Sub
```

`--allow-shell` and `--sandbox` are **independent**: opening the file system
does not enable `Shell`, and enabling `Shell` does not open the file system.

Full details — the `windowstyle` constants, how the task id behaves, and the
`ShellWait` variant — are in [`docs/index.html`](docs/index.html), section
**Shell**.

---

## Data policy (important for a public repo)

**No real client or corporate `.xlsm` file ever goes into git.**

This is a legal requirement (third-party intellectual property), not just
housekeeping. It is enforced at three levels:

1. `.gitignore` has **explicit** rules (`*.xlsm`, `*.xlsb`, `vbaProject.bin`,
   extracted-module directories) — it does not rely on a wildcard alone.
2. The extraction scripts write only into ignored directories.
3. Tests use **synthetic** data only (see `examples/`) and generate their own
   `.xlsx` fixtures in memory.

If you contribute: **do not** upload VBA extracted from a real workbook. Write a
minimal example that shows the construct instead.

---

## Contributing

See [`CONTRIBUTING.md`](CONTRIBUTING.md). Short version:

```bash
cargo build --all-targets   # builds the test binaries too
cargo test                  # 632 tests
cargo fmt --check           # must be clean
```

Or just `./scripts/check.sh` — it runs all of the above plus the real-project
parse check and the EOL/encoding check.

**Every behaviour change needs a test.** When you find a difference from Excel,
record the measurement as a comment **and** lock it with a test.

---

## Status

| | |
|---|---|
| Tests | **417** (205 unit + 91 integration + 89 parser features + 10 tutorial + 22 sandbox/shell/CLI) |
| Real VBA projects parsed | **47/47** modules (14 421 lines) and **38/38** modules (7 081 lines) |
| External crates | **1** (`miniz_oxide`, for `.xlsx` ZIP). CFB, MS-OVBA, codepages and the mini-regex are all hand-written |

### Known limitations

| Limitation | Workaround |
|---|---|
| **`ByRef` assignment of a whole variable** (`Sub S(ByRef a): a = arr`) does not propagate back | mutate an element (`a(i) = x` works) or return a new value |
| `Shell` is **off by default** and does not detect a missing program | pass `--allow-shell`; use `ShellWait` when the outcome matters |
| `WorksheetFunction.*` | not supported (Excel COM) |
| `UserForms`, event handling, `GoSub/Return`, the VBA debugger | not supported |
| Multi-byte codepages (Japanese/Chinese/Korean/Thai) | recognised and **refused visibly** instead of silently mangling text |
| `c(i)(j)` on a `Collection` | use `c.Item(i)(j)` |

---

## License

MIT — see [`LICENSE`](LICENSE).

VBA, Excel and Office are trademarks of Microsoft Corporation. This project is
not affiliated with, or endorsed by, Microsoft.

