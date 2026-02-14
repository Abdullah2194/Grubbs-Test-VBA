Option Explicit

' ============================
' Grubbs' Test (Two-sided) + Graph
' ============================
' - Detects a single outlier (most extreme point)
' - Uses Gcrit formula with t distribution:
'   t = TINV( alpha/n, df=n-2 )  (two-tailed)
'   Gcrit = ((n-1)/Sqr(n)) * Sqr( t^2 / ( (n-2) + t^2 ) )
'
' Requirements:
' - n >= 3
' - Data should be approximately normal (Grubbs assumption)

Public Sub Grubbs_Test_WithGraph()
    ' >>> CHANGE THIS RANGE to your data range <<<
    ' Example: results in A2:A13
    Dim rng As Range
    Set rng = ActiveSheet.Range("A2:A13")

    ' >>> CHANGE alpha if needed (0.05 common) <<<
    Dim alpha As Double
    alpha = 0.05

    Dim x() As Double, n As Long
    n = Grubbs_ReadNumericValues(rng, x)
    If n < 3 Then
        MsgBox "Grubbs test needs at least 3 numeric values.", vbExclamation
        Exit Sub
    End If

    Dim meanVal As Double, sdVal As Double
    meanVal = Grubbs_Mean(x, n)
    sdVal = Grubbs_SampleSD(x, n, meanVal)
    If sdVal <= 0# Then
        MsgBox "Standard deviation is zero (or invalid).", vbExclamation
        Exit Sub
    End If

    ' Find most extreme point
    Dim i As Long, idx As Long
    Dim maxDev As Double, dev As Double
    maxDev = -1#: idx = -1
    For i = 1 To n
        dev = Abs(x(i) - meanVal)
        If dev > maxDev Then
            maxDev = dev
            idx = i
        End If
    Next i

    Dim G As Double, Gcrit As Double
    G = maxDev / sdVal
    Gcrit = Grubbs_Gcrit(n, alpha)

    Dim isOutlier As Boolean
    isOutlier = (G > Gcrit)

    ' Create report sheet
    Dim wsR As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next
    Worksheets("Grubbs_Report").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set wsR = Worksheets.Add(After:=Worksheets(Worksheets.Count))
    wsR.Name = "Grubbs_Report"

    ' Header
    wsR.Range("A1").Value = "Grubbs' Outlier Test (Two-sided) + Chart"
    wsR.Range("A1").Font.Bold = True
    wsR.Range("A1").Font.Size = 14

    ' Summary table
    wsR.Range("A3").Value = "Input Range"
    wsR.Range("B3").Value = "'" & rng.Parent.Name & "'!" & rng.Address(False, False)

    wsR.Range("A4").Value = "n"
    wsR.Range("B4").Value = n

    wsR.Range("A5").Value = "alpha"
    wsR.Range("B5").Value = alpha

    wsR.Range("A6").Value = "Mean"
    wsR.Range("B6").Value = meanVal

    wsR.Range("A7").Value = "SD (sample)"
    wsR.Range("B7").Value = sdVal

    wsR.Range("A8").Value = "Most extreme value"
    wsR.Range("B8").Value = x(idx)

    wsR.Range("A9").Value = "Index (within numeric list)"
    wsR.Range("B9").Value = idx

    wsR.Range("A10").Value = "G = max|xi-mean|/SD"
    wsR.Range("B10").Value = G

    wsR.Range("A11").Value = "G critical"
    wsR.Range("B11").Value = Gcrit

    wsR.Range("A12").Value = "Decision"
    wsR.Range("B12").Value = IIf(isOutlier, "OUTLIER (reject)", "NOT OUTLIER")
    wsR.Range("B12").Font.Bold = True

    If isOutlier Then
        wsR.Range("B12").Interior.ColorIndex = 22 ' light yellow
    End If

    wsR.Columns("A:B").AutoFit

    ' Data table for chart
    ' Columns:
    ' A: Index, B: Value, C: OutlierValue (only for outlier index), D: MeanLine, E: UpperLimit, F: LowerLimit
    wsR.Range("A15").Value = "Index"
    wsR.Range("B15").Value = "Value"
    wsR.Range("C15").Value = "Outlier (if any)"
    wsR.Range("D15").Value = "Mean"
    wsR.Range("E15").Value = "Upper Limit"
    wsR.Range("F15").Value = "Lower Limit"
    wsR.Range("A15:F15").Font.Bold = True

    Dim upperL As Double, lowerL As Double
    upperL = meanVal + (Gcrit * sdVal)
    lowerL = meanVal - (Gcrit * sdVal)

    For i = 1 To n
        wsR.Cells(15 + i, "A").Value = i
        wsR.Cells(15 + i, "B").Value = x(i)
        If i = idx And isOutlier Then
            wsR.Cells(15 + i, "C").Value = x(i)
        Else
            wsR.Cells(15 + i, "C").Value = vbNullString
        End If
        wsR.Cells(15 + i, "D").Value = meanVal
        wsR.Cells(15 + i, "E").Value = upperL
        wsR.Cells(15 + i, "F").Value = lowerL
    Next i

    wsR.Columns("A:F").AutoFit

    ' Create chart
    Dim chtObj As ChartObject
    Set chtObj = wsR.ChartObjects.Add(Left:=wsR.Range("H3").Left, _
                                      Top:=wsR.Range("H3").Top, _
                                      Width:=520, Height:=300)

    Dim lastDataRow As Long
    lastDataRow = 15 + n

    With chtObj.Chart
        .ChartType = xlXYScatterLinesNoMarkers
        .HasTitle = True
        .ChartTitle.Text = "Grubbs Test Plot (Index vs Value)"

        ' Series 1: All values
        .SeriesCollection.NewSeries
        .SeriesCollection(1).Name = "Value"
        .SeriesCollection(1).XValues = wsR.Range("A16:A" & lastDataRow)
        .SeriesCollection(1).Values = wsR.Range("B16:B" & lastDataRow)

        ' Series 2: Outlier highlighted (if outlier)
        .SeriesCollection.NewSeries
        .SeriesCollection(2).Name = "Outlier"
        .SeriesCollection(2).XValues = wsR.Range("A16:A" & lastDataRow)
        .SeriesCollection(2).Values = wsR.Range("C16:C" & lastDataRow)
        .SeriesCollection(2).ChartType = xlXYScatter
        .SeriesCollection(2).MarkerStyle = xlMarkerStyleCircle
        .SeriesCollection(2).MarkerSize = 9

        ' Series 3: Mean line
        .SeriesCollection.NewSeries
        .SeriesCollection(3).Name = "Mean"
        .SeriesCollection(3).XValues = wsR.Range("A16:A" & lastDataRow)
        .SeriesCollection(3).Values = wsR.Range("D16:D" & lastDataRow)

        ' Series 4: Upper limit
        .SeriesCollection.NewSeries
        .SeriesCollection(4).Name = "Upper Limit"
        .SeriesCollection(4).XValues = wsR.Range("A16:A" & lastDataRow)
        .SeriesCollection(4).Values = wsR.Range("E16:E" & lastDataRow)

        ' Series 5: Lower limit
        .SeriesCollection.NewSeries
        .SeriesCollection(5).Name = "Lower Limit"
        .SeriesCollection(5).XValues = wsR.Range("A16:A" & lastDataRow)
        .SeriesCollection(5).Values = wsR.Range("F16:F" & lastDataRow)

        .Axes(xlCategory).HasTitle = True
        .Axes(xlCategory).AxisTitle.Text = "Index"
        .Axes(xlValue).HasTitle = True
        .Axes(xlValue).AxisTitle.Text = "Value"
        .Legend.Position = xlLegendPositionBottom
    End With

    MsgBox "Grubbs report created: 'Grubbs_Report'.", vbInformation
End Sub


' ---------- Critical value ----------
Private Function Grubbs_Gcrit(ByVal n As Long, ByVal alpha As Double) As Double
    ' two-sided test
    Dim df As Long: df = n - 2
    Dim t As Double

    ' Excel VBA: WorksheetFunction.T_Inv_2T(probability, df)
    ' Use probability = alpha / n (two-tailed)
    t = WorksheetFunction.T_Inv_2T(alpha / n, df)

    Grubbs_Gcrit = ((n - 1) / Sqr(n)) * Sqr((t * t) / (df + (t * t)))
End Function


' ---------- Helpers ----------
Private Function Grubbs_ReadNumericValues(ByVal rng As Range, ByRef x() As Double) As Long
    Dim cell As Range, n As Long: n = 0
    For Each cell In rng.Cells
        If IsNumeric(cell.Value) And Len(cell.Value) > 0 Then
            n = n + 1
            ReDim Preserve x(1 To n)
            x(n) = CDbl(cell.Value)
        End If
    Next cell
    Grubbs_ReadNumericValues = n
End Function

Private Function Grubbs_Mean(ByRef x() As Double, ByVal n As Long) As Double
    Dim i As Long, s As Double: s = 0#
    For i = 1 To n: s = s + x(i): Next i
    Grubbs_Mean = s / n
End Function

Private Function Grubbs_SampleSD(ByRef x() As Double, ByVal n As Long, ByVal meanVal As Double) As Double
    Dim i As Long, ss As Double: ss = 0#
    For i = 1 To n
        ss = ss + (x(i) - meanVal) * (x(i) - meanVal)
    Next i
    If n > 1 Then
        Grubbs_SampleSD = Sqr(ss / (n - 1))
    Else
        Grubbs_SampleSD = 0#
    End If
End Function
