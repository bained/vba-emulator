# Keywords — all 51 reserved + 2 contextual

> The lexer's complete table. `is_builtin()` and the parser both read it.

## Hard keywords (cannot be identifiers)

`Open Close Write Input Seek Lock Unlock Binary Append ParamArray Sub
Function End Dim As If Then Else ElseIf For To Step Next Do Loop While
Wend Until Select Case Exit Print Debug Let Set Call And Or Not Xor Mod
True False Nothing Empty Null Is Like ByVal ByRef Optional Public Private
Property Get New Me Attribute Option Explicit Version Class Begin Static
Assert Type Enum With ReDim Preserve Each Erase In Const On Error Resume
GoTo`

**51 words.** Using one as a variable name is a parse error:

```vba
Dim then As Long      ' Parse error: expected an identifier, got
                      ' Keyword(Then) (reserved keyword - cannot be a name)
```

## Contextual keywords (CAN be identifiers)

Only two: **`Version`** and **`Step`**.

```vba
Dim version As Long
version = 3           ' 3
Dim step As Long
step = 4              ' 4

For i = 1 To 4 Step 2 ' still works as a keyword
Next i
```

Why they must be contextual:

| Word | Elsewhere it is |
|---|---|
| `Version` | the first line of a `.cls` — `VERSION 1.0 CLASS` |
| `Step` | `For … To … Step n` |

Real extracted code uses both as variables (`modSchema.bas`:
`Dim version As Long`), so rejecting them broke the parse.

⚠️ **`VERSION 1.0 CLASS` is still recognised** — the parser looks for the
*raw* `Version` token at the top of a `.cls`, not through the identifier
path.

## Not keywords (safe as names)

These look reserved but are not, and all of them work as variables:

`values`, `items`, `name`, `path`, `date1`, `count`, `index`, `type` in
some positions, `string`, `length`, `value`, `result`, `data`, `key`.

⚠️ **`Value` is not a keyword either** — `Dim value As Long` works. But
`.Value` after a dot is a *member name*, which is a different code path.

## What is NOT a keyword but IS an operator

| Word | Status |
|---|---|
| `Like` | **keyword** (parser: `BinOp::Like`) |
| `Is` | **keyword** (`BinOp::Is`, object identity) |
| `Mod` | **keyword** (`BinOp::Mod`) |
| `And` `Or` `Not` `Xor` | **keywords** |
| `Eqv` `Imp` | **not implemented** — see below |

## Operators that are NOT words

`+ - * / \ ^ & = <> < <= > >=` — these are `Op` tokens, not keywords.
`\` is the only one that needs care in strings.

## Reserved keyword table by role

| Role | Keywords |
|---|---|
| procedure declarations | `Sub Function Property Get Let Set Public Private Static` |
| variables and arrays | `Dim ReDim Preserve Erase Const` |
| types | `Type End Enum` |
| branching | `If Then Else ElseIf Select Case` |
| loops | `For To Step Next Each In Do Loop While Wend Until Exit` |
| objects | `New Me Nothing` |
| calls | `Call` |
| logic and comparison | `And Or Not Xor Mod Is Like` |
| literals | `True False Empty Null` |
| parameters | `ByVal ByRef Optional ParamArray` |
| errors | `On Error Resume GoTo` |
| file I/O | `Open Close Write Input Seek Lock Unlock Binary Append Print` |
| module header | `Attribute Option Explicit Version Class Begin` |
| output | `Debug Assert` |
| `With` | `With` |

## Things that look like keywords but are builtins

`Mid`, `Len`, `Left`, `Right`, `Trim`, `Split`, `Join`, `Now`, `Date`,
`Time`, `Int`, `Fix`, `Round`, `Format`, `Val`, `Chr`, `Asc`, `Dir`,
`Shell`, `MsgBox` … are **functions**, not keywords. That means:

```vba
Dim Mid As Object     ' legal! — but the local name is shadowed by the
                      ' builtin when called: `Mid(...)` finds the builtin
```

⚠️ **Known trap:** a local variable whose name matches a builtin is
shadowed by the builtin at call sites. `Dim mid As Object` then
`mid(x)` attempts `Mid(x)` and fails with "missing argument #2". Do not
name variables after builtins.

## `Eqv` and `Imp` — **silently not operators**

In Excel they are logical operators (`Eqv` = equivalence, `Imp` =
implication). Here they are **not keywords**, so the lexer produces
`Ident("Eqv")` and the parser fails at the operator position:

```vba
Debug.Print (True Eqv True)
' Parse error: expected operator RParen, got Ident("Eqv")
```

⚠️ **This is worse than a clean error in one case:** `Debug.Print a Eqv b`
prints `a`, then `Eqv`, then `b` **concatenated** — because `Debug.Print`
takes a list of expressions. `Debug.Print True Eqv True` printed
`TrueTrue` (no spacing, no evaluation). Never rely on `Eqv`/`Imp`.

| Operator | Meaning | Workaround |
|---|---|---|
| `a Eqv b` | logical equivalence | `Not (a Xor b)` |
| `a Imp b` | implication | `Not a Or b` |

Since both are free identifiers, you *can* declare them:
`Dim Eqv As Long` works — which would make any accidental use even more
confusing. Do not.

## Case sensitivity

**All keywords are case-insensitive**: `If`, `if`, `IF` are the same.
The lexer lowercases before the table lookup. Likewise identifiers:
`myVar` and `MYVAR` refer to the same variable.

## Line continuations

| Form | Meaning |
|---|---|
| `_` at end of line | continue the statement (must be preceded by a space) |
| `'` | comment to end of line |
| `Rem` | comment (older form) |
| `:` | statement separator on one line |

```vba
Dim total As Long
total = 1 + 2 + _
        3
Debug.Print total      ' 6
```

⚠️ **A comment cannot follow `_`.** `x = 1 + _ ' note` is invalid; the
continuation must be the last thing on the line.

## See also

- `syntax/statements/_all.md`, `syntax/operators/_all.md`
- `05-lint.md` — the lint rules that catch misuse
- `HANDOVER.md` — why `Version`/`Step` were added (fix 4)
