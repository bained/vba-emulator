# Overview

**vba-emulator** runs VBA source code outside Excel.

It takes a `.bas` or `.cls` file (or plain `.vba` text), parses it with a
real VBA grammar, and executes it. Output goes to stdout via
`Debug.Print`. Nothing else is needed — no Excel, no Office, no Windows
automation.

## The problem it solves

There is no way to test a VBA macro without opening Excel. That means:

- You cannot run VBA in CI.
- You cannot run VBA on Linux or macOS.
- You cannot diff a macro's output against an expectation.
- An AI assistant cannot check its own VBA before you paste it into the
  editor.

This tool removes the dependency for the **pure-VBA part** of a macro:
string handling, arithmetic, dates, arrays, dictionaries, file I/O,
error handling, class modules.

## What it is not

It is **not** an Excel replacement. There is no `Range`, no `Cells`, no
`Worksheet`. See [limits.md](limits.md) — read it before writing code.

The intended workflow is a split:

```
┌──────────────────────────────┐
│  Excel glue (Range, Cells)   │  ← thin, tested in Excel
├──────────────────────────────┤
│  Pure VBA logic              │  ← thick, tested here, fast
│  (strings, dates, arrays)    │
└──────────────────────────────┘
```

Most real macros are 10% Excel plumbing and 90% logic. The 90% is what
this tool tests.

## Numbers

| | |
|---|---|
| Built-in functions | 81 pure + 19 stateful (file/env/process/UI) |
| Constants | 110 (`vb*`, `xl*`) with exact Excel values |
| Lint rules | 11 (L1-L11), each mirroring an Excel compile error |
| Tests | 417 |
| Dependencies | **zero** — no crates at all |
| Binary size | ~590 KB (Windows release) |

Zero dependencies is deliberate: the tool must build anywhere, forever,
without a supply-chain risk.

## What works

- Full statement set: `If`/`Select Case`, `For`/`For Each`/`Do`/`While`,
  `With`, `On Error`, `GoTo`/`GoSub`, `Exit`, `ReDim`, `Erase`
- Procedures: `Sub`, `Function`, `Property Get/Let/Set`, `Optional`,
  `ParamArray`, `ByRef`/`ByVal`, `Static`
- Types: `Integer`, `Long`, `Single`, `Double`, `Currency`, `String`,
  `Boolean`, `Date`, `Byte`, `Variant`, `Object`, UDTs, `Enum`
- Objects: class modules with `Class_Initialize`/`Class_Terminate`,
  `Set`, `Is Nothing`, `TypeOf`
- Collections: `Dictionary` (with `CompareMode`), `Collection`, arrays
  (multi-dimensional, `ReDim Preserve`)
- File I/O: `Open`/`Close`/`Print #`/`Write #`/`Input #`/`Line Input #`,
  binary `Get`/`Put`, `Dir`, `FileCopy`, `Kill`, `MkDir`, `RmDir`
- Error handling: `Err.Number`, `Err.Description`, `Err.Raise`,
  `On Error Resume Next`, `Resume`, `Resume Next`
- Formatting: `Format` with `0`, `#`, `,`, `%`, date/time patterns,
  named formats
- Deterministic `Rnd` (matchable across runs with `Randomize n`)

## How it runs

```
$ vba-emulator hello.vba
Sum 1..10 = 55
```

- `Debug.Print` writes one line per call.
- A `Function` named on the command line prints its return value.
- Exit code `0` on success, `1` on a parse or runtime error.

## Where to go next

- [Installation](01-installation.md) — get a binary, or build
- [CLI reference](02-cli.md) — flags and exit codes
- [LIMITS](limits.md) — what does not work
- [Working with AI](ai-workflow.md) — prompt patterns that actually work
