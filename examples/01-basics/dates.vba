Option Explicit

' ==========================================================
' Example: dates (Date = OLE Automation serial) - valid VBA.
' Shows DateSerial, DateDiff, DateAdd, Format, Weekday, and a
' typical tax question: has the holding period been reached
' (e.g. 1 year for long-term gains on shares/ETFs)?
' ==========================================================

Sub Main()
    Dim buyDate As Date
    Dim sellDate As Date
    buyDate = DateSerial(2023, 3, 15)
    sellDate = DateSerial(2024, 4, 2)

    Debug.Print "Bought: " & Format(buyDate, "dd.mm.yyyy")
    Debug.Print "Sold:   " & Format(sellDate, "dd.mm.yyyy")

    ' How many days it was held
    Debug.Print "Days held: " & DateDiff("d", buyDate, sellDate)
    Debug.Print "Months:    " & DateDiff("m", buyDate, sellDate)

    ' The date on which the 1-year holding period completes
    Dim oneYearLater As Date
    oneYearLater = DateAdd("yyyy", 1, buyDate)
    Debug.Print "One year after buy: " & Format(oneYearLater, "yyyy-mm-dd")

    ' Does the sale qualify for the long-term rate?
    If sellDate >= oneYearLater Then
        Debug.Print "Bracket: long-term (>= 1 year)"
    Else
        Debug.Print "Bracket: short-term (< 1 year)"
    End If

    ' Day of the week of the purchase
    Debug.Print "Bought on: " & WeekdayName(Weekday(buyDate))

    ' Quarter of the sale (tax quarter)
    Dim q As Long
    q = ((Month(sellDate) - 1) \ 3) + 1
    Debug.Print "Quarter: Q" & q & " " & Year(sellDate)
End Sub
