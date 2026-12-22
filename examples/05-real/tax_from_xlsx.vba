Option Explicit

' ==========================================================
' Example: reading from a real .xlsx - a tax calculation.
' Valid VBA that you paste into Excel and it works.
'
' Reads purchases (date, quantity, price) from the "Purchases" sheet,
' computes the total with a 7.5% fee, writes the result to "Report".
' ==========================================================

Sub Main()
    Dim ws As Object
    Dim rep As Object
    Dim lastRow As Long
    Dim i As Long
    Dim total As Double
    Dim fees As Double
    Dim qty As Double
    Dim price As Double

    Set ws = Worksheets("Purchases")
    Set rep = Worksheets("Report")

    lastRow = ws.UsedRange.Rows.Count
    Debug.Print "Data rows: " & lastRow

    total = 0
    For i = 2 To lastRow
        qty = ws.Cells(i, 2).Value
        price = ws.Cells(i, 3).Value
        total = total + qty * price
    Next i

    fees = total * 0.075
    Debug.Print "Subtotal:     " & Format(total, "#,##0.00")
    Debug.Print "Fees (7.5%):  " & Format(fees, "#,##0.00")
    Debug.Print "Total:        " & Format(total + fees, "#,##0.00")

    rep.Range("A1").Value = "Total"
    rep.Range("B1").Value = total + fees
    Debug.Print "Written to Report!B1"

    ' Read it back - proves the write went through
    Debug.Print "Read back:    " & Format(rep.Range("B1").Value, "#,##0.00")
End Sub
