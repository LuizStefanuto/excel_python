Option Explicit

Sub BuildCharts(varList As Variant)

    Dim wsData As Worksheet: Set wsData = ThisWorkbook.Worksheets("Análise_Exploratória_Quali")
    
    If Not wsData Is Nothing Then
        If wsData.ChartObjects.Count > 0 Then wsData.ChartObjects.Delete
    End If

  
    Dim loData As ListObject
    Dim chartW As Double, chartH As Double
    Dim startTop As Double, startLeft As Double
    Dim idx As Long
    
    chartW = 420
    chartH = 250
    
    ' Position charts below the absolute lowest table on the sheet
    startTop = (GetLowestRow(wsData) * 15) + 60 ' 15 is approx height of a row
    startLeft = 10
    
    idx = 0
    
    Dim varName As Variant
    For Each varName In varList
        For Each loData In wsData.ListObjects
            If loData.Range.Cells(1, 1).Value = varName Then
                Call Build_Quali_Chart(loData, _
                    leftPos:=startLeft + ((idx Mod 4) * (chartW + 10)), _
                    topPos:=startTop + ((idx \ 4) * (chartH + 10)), _
                    chartW:=chartW, _
                    chartH:=chartH)
                idx = idx + 1
                Exit For
            End If
        Next loData
    Next varName
    
    
End Sub

