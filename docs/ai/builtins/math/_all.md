# Math functions — all of them

One page with every math function. Each entry links to its own file for
the full contract and gotchas.

| Function | Signature | Short |
|---|---|---|
| [Abs](abs.md) | `Abs(n)` | absolute value |
| [Atn](atn.md) | `Atn(n)` | arctangent, radians |
| [CBool](cbool.md) | `CBool(e)` | to Boolean |
| [CByte](cbyte.md) | `CByte(e)` | to Byte 0..255 |
| [CDbl](cdbl.md) | `CDbl(e)` | to Double |
| [CInt](cint.md) | `CInt(e)` | to Integer, banker's rounding |
| [CLng](clng.md) | `CLng(e)` | to Long, banker's rounding |
| [Cos](cos.md) | `Cos(n)` | cosine, radians |
| [CSng](csng.md) | `CSng(e)` | to Single (returns Double here) |
| [Exp](exp.md) | `Exp(n)` | e to the power n |
| [Fix](fix.md) | `Fix(n)` | truncate toward zero |
| [Hex](hex.md) | `Hex(n)` | hexadecimal string |
| [Int](int.md) | `Int(n)` | floor (round down) |
| [Log](log.md) | `Log(n)` | natural logarithm |
| [Oct](oct.md) | `Oct(n)` | octal string |
| [Randomize](randomize.md) | `Randomize [n]` | seed the RNG |
| [Rnd](rnd.md) | `Rnd[(n)]` | pseudo-random number |
| [Round](round.md) | `Round(n[, places])` | banker's rounding |
| [Sgn](sgn.md) | `Sgn(n)` | -1, 0 or 1 |
| [Sin](sin.md) | `Sin(n)` | sine, radians |
| [Sqr](sqr.md) | `Sqr(n)` | square root |
| [Tan](tan.md) | `Tan(n)` | tangent, radians |
| [Val](val.md) | `Val(s)` | leading number from a string |

## The five traps, in one place

```
CInt(2.5) = 2          banker's rounding, not 3
CInt(True) = -1        Boolean True is -1, not 1
Int(-3.7) = -4         Int floors
Fix(-3.7) = -3         Fix truncates — different function
-7 \ 2 = -3            integer division truncates toward zero
-7 Mod 3 = -2          Mod takes the sign of the dividend
```

## Not implemented

Nothing in this group is missing as of v1.0.1. In v1.0.0 `Hex` and `Oct`
were absent; both were added.

## Differences from Excel — the complete list

| Function | Difference |
|---|---|
| `Abs`, `Int`, `Fix` | `TypeName` is `Double`, Excel gives Integer/Long |
| `CSng` | returns `Double`; `VarType` is 5, not 4 |
| `Hex`, `Oct` | no `Integer`/`Long` distinction, so `Hex(-1&)` gives 16 bits |
| `Rnd` | different sequence from Excel (different algorithm) |
| `CInt("")` | raises `Err 1`, Excel raises `Err 13` |

Everything else now matches Excel, including the error numbers for
`CInt`/`CLng`/`CByte` overflow (6), `Sqr`/`Log` domain errors (5), and
`CBool` on strings (13). Those were wrong in v1.0.0 — see `_FIXED.md`.

Every one of these is documented in the individual file. Read the file
for the function you are about to use.

