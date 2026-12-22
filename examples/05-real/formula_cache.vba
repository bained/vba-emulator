' Formula caching - why `.Value` must not return a stale number.
' Check with: see the integration test `formula_*`
'
' IMPORTANT: this example needs an .xlsx with formulas. Run it through
' scripts/run-xlsx.sh, or see tests/integration.rs (formula_* tests)
' for the programmatic version.

Option Explicit

' The situation the EMULATOR gets right:
'
'   the .xlsx contains:  A1 = 10,  B1 = 20,  C1 = =A1+B1  (cached as 30)
'
' If the code does:  Range("A1").Value = 100
' then C1 is no longer 30 - but the .xlsx still holds the old <v>30</v>.
' The emulator marks the cache invalid so it does not silently return a wrong number.

Sub Main()
    ' --- 1. Before the change the cache is valid ---
    Debug.Print "C1 before: " & Range("C1").Value        ' 30

    ' --- 2. Change a cell C1 depends on ---
    Range("A1").Value = 100

    ' --- 3. After the change the cache is INVALID ---
    ' .Value returns Empty (not the old 30!), .Text shows #STALE!
    Debug.Print "C1 after:  [" & Range("C1").Value & "]"  ' []
    Debug.Print "C1.Text:   " & Range("C1").Text           ' #STALE!

    ' --- 4. An unrelated cell does not touch the cache ---
    Range("Z50").Value = 999
    Debug.Print "C1 again:  " & Range("C1").Value          ' still Empty
End Sub

' Why this, instead of evaluating the formulas?
'
' A full formula engine is a separate project (hundreds of functions,
' dependencies, circular refs). It is better NOT to lie: the cached number is
' correct only while nobody has touched the dependencies. Once touched -> mark it.
'
' If you need the real value, compute it in the VBA code itself:
'
'   Dim a As Double, b As Double
'   a = Range("A1").Value
'   b = Range("B1").Value
'   Range("C1").Value = a + b      ' <-- this always works
