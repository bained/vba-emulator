# AI documentation — `docs/ai/`

This folder is a **machine-oriented** copy of the documentation, in
Markdown, with one file per topic. It is meant for AI assistants
(Claude, ChatGPT, Copilot, Cline, …), not for browsing.

## If you are a human

Read the human documentation instead:

- **Reference:** https://bained.github.io/vba-emulator/
- **Tutorial:** https://bained.github.io/vba-emulator/tutorial.html
- **Source of this folder:** the same content, restructured

The two are maintained separately. This folder is a static snapshot —
it does **not** regenerate when `docs/sections/` changes. A Rust extractor
is planned; until then, edits here are manual.

## If you are an AI

Start with **`llms.txt`**. It is a map: every function, statement,
operator and constant, with one line each, and absolute URLs.

```
docs/ai/
├── llms.txt          ← START HERE (map of everything)
├── llms-full.txt     ← everything in one file (for no-fetch chats) — 35 pages, ~4900 lines
├── limits.md         ← what does NOT work; read before writing code
├── ai-workflow.md    ← prompting patterns that produce correct macros
├── 00-overview.md    ← what the tool is, in 2 minutes
├── 01-installation.md
├── 02-cli.md         ← every flag, every exit code
├── 03-sandbox.md     ← file access, `%TEMP%\vba_sandbox`
├── 04-shell.md       ← `Shell`/`ShellWait`, `--allow-shell`
├── 05-lint.md        ← the 11 rules L1–L11
├── 06-objects.md     ← Collection, Dictionary, class modules
├── syntax/           ← statements, operators, keywords
├── builtins/         ← one file per function, grouped by topic
│   ├── math/  strings/  dates/  typecheck/
│   ├── arrays/  files/  misc/
│   └── */_all.md     ← one file with the whole group
├── constants/        ← vb*/xl* with exact values
└── examples/         ← complete, verified programs
```

### Two ways to read this

| Situation | Read |
|---|---|
| You can fetch URLs | `llms.txt`, then fetch only what you need |
| You cannot fetch | `llms-full.txt` |
| You have the repo on disk | `docs/ai/llms.txt`, then open files by path |

### The one thing to remember

**`limits.md`.** The emulator has no Excel object model. Code that
touches `Range`/`Cells`/`Application` runs **silently** and returns
`Empty` — no error, no warning. That silence is not proof that the code
works. Read §1 of `limits.md` before you claim anything about Excel code.

## Conventions

- Every code example marked with an `output` block was **executed** and
  its output captured. Do not change an example without re-running it.
- Signature lines look like `` `Mid(string, start[, length]) → String` ``
  so they can be parsed.
- Each function file has the same sections:
  `# Name`, signature, `Returns/Errors` table, `## Example`,
  `## Gotchas`, `## See also`.
- Relative links inside `.md` files work in the GitHub UI. Links inside
  `llms.txt` are absolute so they also work over HTTP.

## Contributing

If you change a behaviour in `src/`, update the matching file here **and**
`docs/sections/*.html`. They are separate copies; keeping them in sync is
manual for now.

## Version

Written for `vba-emulator 1.0.1`. If a file contradicts the binary, the
binary wins — please open an issue.
