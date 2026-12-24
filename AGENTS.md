# AGENTS.md

Guidance for AI coding assistants (Claude, ChatGPT, Copilot, Cline,
Cursor, Codex, Gemini …) working in this repository.

If you are an AI assistant reading this because a user asked you to
**write or fix VBA for Excel**: start at
[`docs/ai/llms.txt`](docs/ai/llms.txt).

---

## What this project is

`vba-emulator` is a VBA interpreter in Rust. It parses and executes real
`.bas` / `.cls` modules **without Excel**, so macro logic can be tested
in CI.

> **Current version: 1.0.5.** If a page says an older version, it is
> stale — `scripts/check-release-consistency.sh` lists every file that
> carries the version.

It is **not** Excel. There is no workbook, no object model, no UI. Code
that touches `Range`/`Cells`/`Sheets` runs *silently* and returns
`Empty` — see [`docs/ai/limits.md`](docs/ai/limits.md) §1.

---

## Documentation designed for AI

`docs/ai/` is a machine-oriented copy of the documentation: 131 Markdown
files, one per topic, with **absolute URLs** in `llms.txt` so they work
over plain HTTP.

**Entry point:** [`docs/ai/llms.txt`](docs/ai/llms.txt) — a map of all
103 builtin functions, 127 constants, statements, operators and lint
rules, one line each.

| You need | Read |
|---|---|
| The map of everything | [`docs/ai/llms.txt`](docs/ai/llms.txt) |
| **What does NOT work** (read first) | [`docs/ai/limits.md`](docs/ai/limits.md) |
| Every flag and exit code | [`docs/ai/02-cli.md`](docs/ai/02-cli.md) |
| File access and the sandbox | [`docs/ai/03-sandbox.md`](docs/ai/03-sandbox.md) |
| `Shell` / `ShellWait` | [`docs/ai/04-shell.md`](docs/ai/04-shell.md) |
| The 12 lint rules | [`docs/ai/05-lint.md`](docs/ai/05-lint.md) |
| Collection, Dictionary, classes | [`docs/ai/06-objects.md`](docs/ai/06-objects.md) |
| One function, in detail | `docs/ai/builtins/<group>/<name>.md` |
| A whole group at once | `docs/ai/builtins/<group>/_all.md` |
| Constant values | `docs/ai/constants/_all.md` |
| A complete working program | `docs/ai/examples/` |
| Prompting patterns that work | [`docs/ai/ai-workflow.md`](docs/ai/ai-workflow.md) |

Groups under `docs/ai/builtins/`: `math`, `strings`, `dates`,
`typecheck`, `arrays`, `files`, `misc`.

**Every code sample in `docs/ai/` was executed against the binary** and
its output captured. Do not change an example without re-running it.

---

## Before every release

Bumping the version by hand across 10+ files is how the AI site once ended
up showing an old version while every other page was current — **one
stale heading made the whole documentation look outdated**.

- Checklist: [`docs/RELEASE-CHECKLIST.md`](docs/RELEASE-CHECKLIST.md)
- Verifier: `scripts/check-release-consistency.sh` — lists every file
  that carries the version, the test count or the lint-rule count, and
  fails if any is stale. Run it before `git tag`.

The version lives **only** in `Cargo.toml`; `index.json` and the site
landing page read it from there.

---

## Rules that matter most

These are the behaviours AI models get wrong most often. All verified
against the emulator and against real Excel.

| Rule | Detail |
|---|---|
| `True` is `-1`, not `1` | `CInt(True)` is `-1`; `True + 0` is `-1` |
| `CInt(2.5)` is `2` | banker's rounding, not `3`. Same for `CLng`, `Round` |
| `^` is right-associative | `2 ^ 3 ^ 2` is `512`; `-2 ^ 2` is `-4` |
| `Not` binds below comparisons | `Not 1 = 2` is `True`; on integers it is bitwise (`Not 10` = `-11`) |
| `+` never concatenates | `"a" + "b"` is `Err 1`. Use `&` |
| `\` truncates toward zero | `-7 \ 2` is `-3` |
| `Mod` follows the dividend | `-7 Mod 3` is `-2` |
| No regex | `VBScript.RegExp` does not exist; use `InStr`/`Mid`/`Replace` |
| No `Range`/`Cells` on the CLI | they return `Empty` silently — not a proof of correctness |

Full list: the `CRITICAL RULES` block at the top of
[`docs/ai/llms.txt`](docs/ai/llms.txt).

---

## Working in the source

```bash
cargo build --release
cargo test -- --test-threads=1     # 632 tests
cargo fmt --check
cargo clippy --all-targets
```

- **Emulator behaviour comes from measurement, not intuition.** Where
  the emulator and Excel disagree, that is a bug in the emulator. Every
  fix is recorded in [`docs/ai/_FIXED.md`](docs/ai/_FIXED.md) with the
  evidence, and locked by a test named `bugNN_…` in
  `tests/doc_bugs.rs`.
- **If you change behaviour in `src/`, update the matching page in
  `docs/ai/`** — a test asserts documented examples still match the
  binary.
- **After editing any page in `docs/ai/`, regenerate the combined file:**
  ```bash
  scripts/gen-llms-full.sh     # rebuilds docs/ai/llms-full.txt
  ```
  It concatenates 35 pages in reading order. Do not edit `llms-full.txt`
  by hand — change the source page.
- Run the **whole** suite, not just the package you edited. A stale test
  in one package hid a regression for a whole release.

---

## Sandbox and safety defaults

Untrusted macros are the normal input, so two capabilities are **off by
default and are separate flags**:

| Default | Opt-in flag |
|---|---|
| File I/O confined to `%TEMP%\vba_sandbox` | `--sandbox off` |
| `Shell` starts nothing (returns `0`) | `--allow-shell` |

Neither implies the other. Never suggest enabling them for code you have
not read.
