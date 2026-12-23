# Linter — L1 to L12

> `--lint` reports errors a **real Excel** would raise, without running
> anything. 12 rules. Safe on untrusted code.

```
vba-emulator --lint file.vba
vba-emulator --lint a.bas b.cls           # each file, one report
vba-emulator --lint --strict file.vba     # warnings fail too
```

## Exit codes

| Code | Meaning |
|---|---|
| `0` | No errors (a warning alone still exits `0` without `--strict`) |
| `1` | At least one **error**, or a **warning** with `--strict` |
| `2` | Bad command line (no file, unknown option, unreadable file) |

Output is one line per issue, on **stdout**:

```
ERROR L2 (line 12): undeclared variable `x` in `Main` (module has `Option Explicit`)
WARN  L7 (line 1): missing `Option Explicit` - typos in names will not be caught
```

Format: `` <SEVERITY> <CODE> (line <n>): message `` where SEVERITY is
`ERROR` or `WARN ` (padded to 5 characters, so the columns line up).
L1 and L2 include the line number; L4–L8 and L11 omit `(line n)`.

⚠️ `ERROR ` goes to **stdout**, not stderr — `--lint` writes nothing to
stderr unless the file cannot be read.


## The rules

| # | Severity | What it catches | Why Excel cares |
|---|---|---|---|
| **L1** | Error | `Type` / `Enum` declared **after** the first procedure | Excel refuses to compile a module that declares them after code |
| **L2** | Error | Undeclared variable in a module with `Option Explicit` | Excel: *"Variable not defined"* |
| **L3** | Error | `1 / 0` with **literal** operands | Compile-time division by zero in Excel; a variable divisor is not flagged |
| **L4** | Error | `Dim n As Integer` initialised with a literal outside `-32768..32767` | Integer overflow — Excel raises `Err 6` |
| **L5** | Error | `Public Type` in a **standard** `.bas` module | Not allowed in a standard module |
| **L6** | Error | `Resume` with no `On Error` in the procedure | *"Resume without error"* |
| **L7** | **Warning** | No `Option Explicit` in a file of 10+ lines | Not an Excel error, but typos become silent Variants |
| **L8** | Error | `Public Enum` in a standard `.bas` | 🔴 **Excel HANGS** on `Application.Run` over COM (opens a VBE dialog) |
| **L9** | Error | `Print #f, a, b` — a **comma** between file-print arguments | **COMPILE ERROR** — unlike `Debug.Print`, `Print #` accepts only `;` |
| **L10** | Error | `Print #f` with **no** arguments | **COMPILE ERROR** — use `Print #f, ""` for a blank line |
| **L11** | Error | `Len(<numeric literal>)` | **COMPILE ERROR** — `Len` takes `String` or `Variant` |
| **L12** | Error | The **same procedure name twice** with the **same kind** (in one file, or across the files of one project) | *"Ambiguous name detected"* — **COMPILE ERROR** |

⚠️ **L12 does not fire for `Property Get` + `Property Let`/`Set`.** In Excel
those are **one** property with two accessors — the standard read/write
pattern. Before v1.0.3 the emulator rejected every such property; now the
check compares the **kind** as well as the name.

**Only L7 is a warning.** Every other rule is something Excel would
refuse or fail on, which is why `--lint` exits `1` for them.

⚠️ **Several files at once.** `vba-emulator --lint a.bas b.cls` checks
each file and prints `== <file> ==` headers with `<file>: ` prefixes on
every issue. Duplicate procedure names are reported **only** between the
files of one project (a file with `Attribute VB_Name` / `VERSION 1.0
CLASS` is a module; two independent `.vba` test files each with `Sub
Main` are not a project and are not flagged).

⚠️ **Some messages are bilingual.** L3, L5, L8, L9 and L10 carry their
explanation partly in Bulgarian (they were written against measured Excel
behaviour). The `CODE:line:` prefix and the first English clause are
stable, so parse those and ignore the rest.

⚠️ **L9 and L10 produce two lines.** They are also rejected by the
parser, so you get the `L9`/`L10` issue **and** a follow-up line:

```
ERROR L9 (line 3): `Print #` with a comma between arguments is a COMPILE ERROR …
ERROR PARSE: [Parse] Print #: a comma between arguments is a COMPILE ERROR in Excel (measured). Use `;`.
```

Both mean the same thing. Exit code is `1`.


## L7 — the only warning

```vba
' file with >= 10 lines, no Option Explicit
Sub Main()
    ...
End Sub
```

```
L7:1: missing `Option Explicit` - typos in names will not be caught
```

It is a warning because Excel **compiles** such a module. The cost is that
`total = 1` with a typo becomes a silently-empty Variant. Add
`Option Explicit` — then **L2** starts finding real mistakes.

⚠️ A file shorter than **10 lines** is never flagged, so the tiny
examples in [examples/hello.md](examples/hello.md) stay quiet.

## The three "Excel would refuse this" rules

**L9 — a comma in `Print #`.** This is the one people get wrong because
`Debug.Print` accepts both:

```vba
Debug.Print "A", "B"      ' legal - tab-separated
Print #f, "A", "B"        ' COMPILE ERROR in Excel  →  L9
Print #f, "A"; "B"        ' legal - writes "AB"
```

**L10 — an empty `Print #`.**

```vba
Print #f                  ' COMPILE ERROR   →  L10
Print #f, ""              ' legal - a blank line
```

**L11 — `Len` of a numeric literal.**

```vba
Len(42)                   ' COMPILE ERROR   →  L11
Len(CStr(42))             ' legal - 2
Dim v : v = 42 : Len(v)   ' legal - 2 (v is a Variant)
```

`Len` inside a **string** (`"Len(42)"`) is not flagged — the rule masks
string contents before scanning.

## L8 — the dangerous one (Excel hangs)

```vba
' Standard module (a .bas), not a class
Public Enum Colour
    Red = 1
End Enum
```

```
L8:0: `Public Enum Colour` in a standard `.bas` - real Excel HANGS on
      `Application.Run` през COM (отваря VBE диалог). Ползвай `Private Enum`.
```

`Private Enum` in the same place is fine, and `Public Enum` inside a
`.cls` is fine too. The rule only fires for a standard `.bas`.

## L2 — the one that finds real bugs

Requires `Option Explicit`. The rule knows about:

- `Dim` / `Static` at any nesting level — inside `If`, `For`, `For Each`,
  `Do`, `While`, `With`, `Select Case`
- `For` loop variables, `For Each` variables
- procedure parameters and the function's own return name
- `Enum` members, `Const`, `Type` fields

```vba
Option Explicit
Sub Main()
    total = 1        ' L2: undeclared variable `total` in `Main`
End Sub
```

## What lint does NOT do

- **No type checking.** `Dim s As String : s = 5` passes.
- **No cross-module analysis.** A procedure from another module looks
  undeclared, so **run lint on one module at a time**.
- **No Excel object model checks.** `Range("A1").Value` passes; see
  [limits.md](limits.md).
- **Not a formatter.** `cargo fmt` is for Rust, not for VBA here.

## When parsing fails

The AST rules need a parse. If the file does not parse:

```
ERROR PARSE: [Parse 5:9] unexpected token in expression: Op(Amp)
```

Exit code `1`. Fix the parse error first — no rule can look at an AST that
does not exist.

## Recipe

```
vba-emulator --lint --strict module.bas && vba-emulator module.bas
```

Lint first (fast, safe, no side effects), run second. In CI use
`--lint --strict` so a missing `Option Explicit` fails the build.

## See also

- [02-cli.md](02-cli.md) — `--lint` / `--strict`
- [syntax/statements/_all.md](syntax/statements/_all.md) — `Print #` and `Debug.Print`
- [builtins/files/_all.md](builtins/files/_all.md) — `Print #` semantics
- [limits.md](limits.md) — what no rule can catch
