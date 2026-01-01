
Public Function GetLowestRow(ByVal ws As Worksheet) As Long
    Dim lo As ListObject
    Dim bottom As Long, maxBottom As Long
    maxBottom = 1
    For Each lo In ws.ListObjects
        bottom = lo.Range.row + lo.Range.Rows.Count - 1
        If bottom > maxBottom Then maxBottom = bottom
    Next lo
    GetLowestRow = maxBottom
End Function


Public Function Build_Quali_Chart( _
    ByVal lo As ListObject, _
    ByVal leftPos As Double, _
    ByVal topPos As Double, _
    Optional ByVal chartW As Double = 320, _
    Optional ByVal chartH As Double = 200, _
    Optional ByVal yColName As String = "Contagem" _
) As ChartObject

    Dim ws As Worksheet: Set ws = lo.Parent
    Dim co As ChartObject
    Dim ch As Chart
    Dim s As Series
    Dim rngX As Range, rngY As Range, rngPct As Range
    Dim i As Long

    ' 1. Validate Ranges
    On Error Resume Next
    Set rngX = lo.ListColumns(1).DataBodyRange
    Set rngY = lo.ListColumns(yColName).DataBodyRange
    Set rngPct = lo.ListColumns("Porcentagem").DataBodyRange
    On Error GoTo 0

    If rngX Is Nothing Or rngY Is Nothing Then Exit Function

    ' 2. Create the Chart Object
    Set co = ws.ChartObjects.Add(Left:=leftPos, Top:=topPos, Width:=chartW, Height:=chartH)
    Set ch = co.Chart

    With ch
        .ChartType = xlColumnClustered
        .ChartGroups(1).GapWidth = 75
        ' Clear all series
        Do While .SeriesCollection.Count > 0: .SeriesCollection(1).Delete: Loop
        
        ' Add the new series
        Set s = .SeriesCollection.NewSeries
        With s
            .XValues = rngX
            .Values = rngY
            .Name = yColName
            
            
            .ApplyDataLabels
            If lo.ListRows.Count > 2 Then
                .DataLabels.Position = xlLabelPositionInsideBase
            Else
                .DataLabels.Position = xlLabelPositionInsideEnd
            End If
            For i = 1 To .Points.Count
                If Not rngPct Is Nothing Then
                    Dim pctValue As Double: pctValue = rngPct.Cells(i, 1).Value
                    Dim r As Integer, g As Integer, b As Integer
                    .Points(i).DataLabel.Text = Format(pctValue, "0.0%")
                    If pctValue > 0.5 Then
                        r = 0
                        g = 30 ' Keep a tiny bit of green for depth
                        b = Round(255 - (pctValue * 155), 0)
                    Else
                        r = Round(255 * (1 - (pctValue * 2)), 0)
                        g = Round(255 * (1 - (pctValue * 1.5)), 0)
                        b = 255
                    End If
                    .Points(i).Format.Fill.ForeColor.RGB = RGB(r, g, b)
                    With .Points(i).DataLabel.Format.TextFrame2.TextRange.Font
                        .Bold = msoTrue
                        If pctValue > 0.3 Then
                            .Fill.ForeColor.RGB = vbWhite
                        Else
                            .Fill.ForeColor.RGB = vbBlack
                        End If
                    End With
                End If
            Next i
        End With
        
        If lo.ListRows.Count > 2 Then
        
            Dim sAcc As Series
            Set sAcc = .SeriesCollection.NewSeries
        
            With sAcc
                .Name = "Acumulado"
                .Values = lo.ListColumns("Porcentagem_Acumulada").DataBodyRange
                .XValues = rngX
                .ChartType = xlLineMarkers
                .AxisGroup = xlSecondary
                .Format.Line.ForeColor.RGB = RGB(253, 65, 81)
                .MarkerBackgroundColor = RGB(253, 65, 81)
            
                .HasDataLabels = True
                With .DataLabels
                    .Position = xlLabelPositionAbove
                    .NumberFormat = "0.0%"
                     With .Format.TextFrame2.TextRange.Font
                        .Size = 9 ' Slightly smaller than bar labels to avoid clutter
                        .Bold = msoTrue
                        .Fill.ForeColor.RGB = RGB(253, 65, 81)
                    End With
                End With
            End With
        
        
            With .Axes(xlValue, xlSecondary)
                .TickLabels.NumberFormat = "0.0%"
                .MinimumScale = 0
                .MaximumScale = 1
                .TickLabelPosition = xlTickLabelPositionNone
                .HasMajorGridlines = False
                .Border.LineStyle = xlNone
                .MajorTickMark = xlTickMarkNone
                .MinorTickMark = xlTickMarkNone
            End With
            
        End If
        

        ' 4. Formatting
        .HasLegend = False
        .HasTitle = True
        .ChartTitle.Text = CStr(lo.Range.Cells(1, 1).Value)

        ' Remove Gridlines
        On Error Resume Next
        .Axes(xlValue).MajorGridlines.Delete
        .Axes(xlCategory).MajorGridlines.Delete
        On Error GoTo 0
    End With

    Set Build_Quali_Chart = co
End Function
