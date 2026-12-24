# CLAUDE.md

**Current version: 1.0.5.**

See **[AGENTS.md](AGENTS.md)** — it covers this repository, the build and
test commands, the agent entry points, and the rules that matter most.

## The short version for VBA work

Start at **[`docs/ai/llms.txt`](docs/ai/llms.txt)** (map of everything),
then read **[`docs/ai/limits.md`](docs/ai/limits.md)** before writing any
code — it lists what this emulator cannot test.

**The emulator is not Excel.** No workbook, no `Range`/`Cells`/`Sheets`.
Code that touches them runs *silently* and returns `Empty`. That silence
proves nothing about whether the macro works in Excel.

Rules models get wrong most often (all verified against real Excel):

| Rule | Detail |
|---|---|
| `True` is `-1`, not `1` | `CInt(True)` is `-1` |
| `CInt(2.5)` is `2` | banker's rounding |
| `2 ^ 3 ^ 2` is `512` | `^` is right-associative |
| `Not 1 = 2` is `True` | `Not` binds below comparisons |
| `"a" + "b"` is `Err 1` | `+` never concatenates; use `&` |
| `-7 \ 2` is `-3` | `\` truncates toward zero |
| `-7 Mod 3` is `-2` | `Mod` follows the dividend |
| no regex | `VBScript.RegExp` does not exist |

## Commands

```bash
cargo build --release
cargo test -- --test-threads=1     # 632 tests
cargo fmt --check
cargo clippy --all-targets
```

If you change behaviour in `src/`, update the matching page in `docs/ai/`
and add a `bugNN_…` test in `tests/doc_bugs.rs`. Every documented example
was executed against the binary — do not change one without re-running it.
