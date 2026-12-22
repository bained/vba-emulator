# Contributing

Thanks for taking the time. This document is short on purpose.

## Ground rules

1. **Excel wins.** If the emulator and real Excel disagree, Excel is right. Fix
   the emulator, not the test.
2. **Measure, don't guess.** Any behaviour you change or add should come from a
   real observation (a test in Excel, or the VBA documentation). Write the
   measurement into the code as a comment.
3. **Every behaviour change needs a test.** A fix without a test will regress.
4. **No client data.** Never commit `.xlsm`, `.xlsb`, `vbaProject.bin` or VBA
   extracted from a real workbook. See the data policy in the README.

## Getting set up

```bash
git clone <repo>
cd vba-emulator
cargo build --all-targets    # builds the library, the binary AND the test binaries
```

**Why `--all-targets`:** `cargo test` on its own does not build the test binaries
when a previous build was interrupted — you get `running 189 tests` and then
nothing, with no error. `--all-targets` first avoids that.

## Before you push

```bash
./scripts/check.sh
```

That runs:

| Step | What it checks |
|---|---|
| `cargo build --all-targets` | everything compiles, including tests |
| `cargo test` | 357 tests |
| real-project parse | 47/47 modules, if `scripts/_svc` exists locally |
| `cargo fmt --check` | formatting is clean |
| EOL / encoding | changed files are UTF-8 with LF endings |

If `check.sh` is green, your change is ready.

## Adding a language feature

The project is built so that a new feature is **one or two table rows**, not a
new `if` branch. Pick the smallest table:

| Feature | Where |
|---|---|
| Keyword (`Dim`, `Like`, …) | `Keyword` enum + `KEYWORDS` in `src/lexer.rs` |
| Operator | `Op` enum + `OP_TOKENS` (lexer) + `parse_binop` precedence (parser) |
| Statement | one arm in `parse_stmt` + one in `Interp::exec_stmt` |
| Builtin (`Len`, `CStr`, …) | `REGISTRY` in `src/builtins.rs` |
| COM object | `COM_OBJECTS` in `src/objects.rs` |
| Codepage | one `const` + one row in `CODECS` (`src/extract/codepage.rs`) |
| Lint rule | one function in `src/lint.rs` + a test per rule |

## Adding an example

Examples live in `examples/<category>/` and must satisfy **all** of these:

1. It **runs** (`vba-emulator examples/… Main` exits 0).
2. It has a comment explaining what it demonstrates, not just what it does.
3. It is **self-contained** — no external files needed.
4. `--lint` is clean on it.

Add a row to `examples/README.md` so people can find it.

## Reporting a difference from Excel

Please include:

- The **minimal** VBA snippet that shows the difference (5–10 lines).
- What Excel does (version, and the exact value/error).
- What the emulator does.

If your snippet is part of a bigger module and only fails inside it, say so — it
usually means the difference is contextual, and there is a bisection script for
exactly that: `./scripts/svc-bisect.sh <file>` slices a module by procedure and
runs each prefix through the parser.

## Code style

- `cargo fmt` is authoritative. Do not fight it.
- Prefer explicit over clever; the interpreter is meant to be **readable** by
  someone who wants to learn how a VBA interpreter works.
- Comments explain **why**, not what. The "what" is in the code.
- New public items get a doc comment.

## Commit messages

Conventional commits, English:

```
feat(parser): support nested dictionary assignment
fix(lexer): &H is a hex literal, not concatenation
docs: translate README to English
test(lint): L12 for Print # with a comma
chore: format the repo
```

## License of your contribution

By contributing you agree that your work is licensed under the MIT license
(see `LICENSE`).
