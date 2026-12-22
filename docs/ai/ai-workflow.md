# Working with AI on VBA macros

This page is about a workflow, not a feature. It is written for the human
driving the AI, and for the AI reading it.

## The problem this workflow solves

An AI writes VBA that looks right and does not run. There is no feedback
loop: it cannot press F5, cannot read the error, cannot see the output.
The emulator gives it that loop — **if you set it up right**.

Without a loop, an AI "fixes" a bug by changing the text until it reads
better. With a loop, it fixes a bug by making an assertion pass.

## Rule 1 — Put the expected output in the prompt

Bad:

> Write a VBA function that sums the numbers in an array.

Good:

> Write `Function Total(a) As Long` in VBA that sums the numbers.
> It must satisfy:
>
> ```
> Debug.Print Total(Array(1,2,3))    ' prints 6
> Debug.Print Total(Array())         ' prints 0
> Debug.Print Total(Array(-5, 5))    ' prints 0
> ```
>
> These will be run with `vba-emulator`. Do not say it works until you
> have run them.

The expected output turns "looks right" into pass/fail. It also forces
the AI to think about the empty-array case, which it would otherwise
skip.

## Rule 2 — One `Debug.Print` per fact

Each line should be checkable on its own.

```vba
Debug.Print Mid("Hello", 2)          ' ello
Debug.Print Mid("Hello", 10)         ' (empty)
Debug.Print Len("Hello")             ' 5
```

Not:

```vba
Debug.Print "The substring worked correctly for all test cases"
```

An AI reading the second line cannot tell whether it passed.

## Rule 3 — Ask for `--lint` first, not just a run

```
vba-emulator --lint macro.vba     # then
vba-emulator macro.vba            # then
```

A macro can run here and still be rejected by the Excel editor. Lint
rules L1-L11 mirror Excel's compile errors — an undeclared variable
under `Option Explicit`, a `Next` without `For`, a missing `End If`.
Catch those before the AI says "done".

## Rule 4 — Small files, not the whole module

If a 600-line macro fails, nothing is learned. If a 15-line reduction
fails, the failure is visible.

Ask the AI to:

1. Reduce to the smallest snippet that still fails.
2. Fix that.
3. Rebuild upward.

If the reduced snippet **passes**, the bug is a context problem — a
`With` block, a `ByRef` parameter, a name colliding with a built-in.
That is the signal to look at the surrounding code, not the line.

## Rule 5 — Paste the real error, not "it doesn't work"

The emulator's errors are specific:

```
Runtime error: [Runtime] 'a'(1): index 9 out of bounds (LBound=1, UBound=3)
Parse error: [Parse 12:40] expected RParen, got Ident("Like")
```

That second one names the exact token on the exact line. "It doesn't
work" tells the AI nothing and invites a random rewrite.

## Rule 6 — Test the traps on purpose

These are where AI-written VBA most often diverges from Excel. Ask for
them explicitly:

```vba
Debug.Print CInt(True)              ' -1   (not 1)
Debug.Print True + 0                ' -1
Debug.Print CInt(2.5)               ' 2    (banker's rounding)
Debug.Print CInt(3.5)               ' 4
Debug.Print -7 \ 2                  ' -3   (truncates toward zero)
Debug.Print -7 Mod 3                ' -2   (sign of dividend)
Debug.Print Not -1                  ' 0    (bitwise, not logical)
Debug.Print Int(-3.7)               ' -4   (floor)
Debug.Print Fix(-3.7)               ' -3   (truncate)
Debug.Print "a" & &H10              ' a16  (&H is hex, & is concat)
Debug.Print IsEmpty(Empty)          ' True
```

Verified output of the lines above:

```
-1
-1
2
4
-3
-2
0
-4
-3
a16
True
```

⚠️ One difference from Excel to know: `Debug.Print True` prints
`True`, not `-1`. The **value** is `-1` (see `CInt(True)` and
`True + 0`), but Boolean printing uses the word. In Excel,
`Debug.Print True` also prints `True`, so this matches — but do not
conclude from the printed word that the value is `1`.

An AI that gets `True = 1` wrong will get `If x Then` wrong in ways that
stay invisible until production.


## Rule 7 — Never let it "verify" Excel code

This is the most important rule.

```vba
Set r = Range("A1")                 ' SUCCEEDS — returns a stub object
Debug.Print r.Value                 ' prints nothing, NO ERROR
Debug.Print r.Address               ' prints "A1" — looks right, means nothing
```

The emulator cannot tell you whether Excel code works, because it has no
Excel. A macro that reads a worksheet runs silently and produces empty (or
plausible-looking) output. **Silence is not proof.**

So when the code touches `Range`, `Cells`, `Sheets` or `Application`,
say this in the prompt:

> This macro uses `Range`. The emulator has no Excel, so it will silently
> produce empty values. Split it into:
> 1. A pure function that takes and returns arrays/strings (testable here).
> 2. A thin wrapper that reads/writes the sheet (tested in Excel).
> Write and test part 1 first.

That split is the highest-value thing this tool enables. See
[limits.md](limits.md) §1.

## Rule 8 — Demand evidence

> "Run it again and show me the output."

An AI will happily say "I fixed it". Ask for the transcript. If the
output does not appear, it did not run. If the output appears but differs
from what you asked for, it ran and failed.

## A prompt template that works

```
You are writing VBA for Excel. I test it with vba-emulator, which runs
VBA outside Excel.

Constraints:
- No Range/Cells/Sheets/Application — see docs/ai/limits.md.
- Output only through Debug.Print.
- Must work in real Excel too.

Task: <one sentence>

Acceptance criteria — these will be run verbatim:
  Debug.Print Foo(1)     ' expected: 2
  Debug.Print Foo(-1)    ' expected: 0
  Debug.Print Foo("x")   ' expected: error 13

Deliver:
1. The code.
2. The exact command you ran.
3. The exact output you got.
4. If any criterion failed, say so before fixing it.
```

The four deliverables are the point. They make lying visible.

## What to expect from the AI

| Behaviour | Why |
|---|---|
| It writes `True = 1` | most training data is PowerShell/C/JS |
| It uses `Application.Volatile` | copied from real macros |
| It forgets `Set` for objects | easy to miss |
| It claims success without running | the default failure mode |
| It "confirms" `Range` code works | the emulator stays silent, so it looks fine |

Each is caught by the workflow above, not by better prompting.

## Escalation path

1. `--lint` — syntax and declaration errors.
2. Run with expected output — logic errors.
3. Reduce to a minimal file — context errors.
4. Read [limits.md](limits.md) — capability errors.
5. Only then ask the AI to rewrite.

Steps 1-3 cost seconds. Step 5 costs a whole session and often makes
things worse.

## When not to use the emulator

- The macro is mostly `Range`/`Cells` plumbing → test in Excel.
- The macro drives a UserForm → not supported.
- The macro calls an API or a database → no network.
- The bug is visual (formatting, column widths) → not testable here.

For those, use the emulator to test the **logic** they call into, and
Excel to test the rest.

