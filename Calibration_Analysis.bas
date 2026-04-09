Attribute VB_Name = "Module3"
Sub ET_Full_Statistical_Analysis_v2()

    Dim ws As Worksheet
    
    '==============================
    ' SET SHEET (UPDATED)
    '==============================
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("Linear_relationship_2")
    On Error GoTo 0
    
    If ws Is Nothing Then
        MsgBox "Sheet 'Linear_relationship_2' not found!", vbCritical
        Exit Sub
    End If
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    '==============================
    ' CLEAR OLD OUTPUT
    '==============================
    ws.Range("H1:N20").ClearContents
    
    ' Headers
    ws.Range("H2").Value = "Metric"
    ws.Range("I2").Value = "Hargreaves vs FAO-PM"
    ws.Range("J2").Value = "Priestley-Taylor vs FAO-PM"
    
    '==============================
    ' CALCULATIONS
    '==============================
    
    Dim i As Long
    Dim n As Long
    n = lastRow - 1
    
    Dim sum_sq_h As Double, sum_sq_p As Double
    Dim sum_bias_h As Double, sum_bias_p As Double
    Dim sum_obs_mean As Double
    Dim mean_obs As Double
    
    ' Mean of FAO-PM
    mean_obs = Application.WorksheetFunction.Average(ws.Range("B2:B" & lastRow))
    
    For i = 2 To lastRow
        
        ' RMSE
        sum_sq_h = sum_sq_h + (ws.Cells(i, 3) - ws.Cells(i, 2)) ^ 2
        sum_sq_p = sum_sq_p + (ws.Cells(i, 4) - ws.Cells(i, 2)) ^ 2
        
        ' MBE
        sum_bias_h = sum_bias_h + (ws.Cells(i, 3) - ws.Cells(i, 2))
        sum_bias_p = sum_bias_p + (ws.Cells(i, 4) - ws.Cells(i, 2))
        
        ' NSE denominator
        sum_obs_mean = sum_obs_mean + (ws.Cells(i, 2) - mean_obs) ^ 2
        
    Next i
    
    Dim RMSE_H As Double, RMSE_P As Double
    Dim MBE_H As Double, MBE_P As Double
    Dim NSE_H As Double, NSE_P As Double
    
    RMSE_H = Sqr(sum_sq_h / n)
    RMSE_P = Sqr(sum_sq_p / n)
    
    MBE_H = sum_bias_h / n
    MBE_P = sum_bias_p / n
    
    NSE_H = 1 - (sum_sq_h / sum_obs_mean)
    NSE_P = 1 - (sum_sq_p / sum_obs_mean)
    
    ' Correlation
    Dim r_h As Double, r_p As Double
    r_h = Application.WorksheetFunction.Correl(ws.Range("B2:B" & lastRow), ws.Range("C2:C" & lastRow))
    r_p = Application.WorksheetFunction.Correl(ws.Range("B2:B" & lastRow), ws.Range("D2:D" & lastRow))
    
    ' R²
    Dim r2_h As Double, r2_p As Double
    r2_h = r_h ^ 2
    r2_p = r_p ^ 2
    
    '==============================
    ' WRITE RESULTS
    '==============================
    
    ws.Range("H3").Value = "Correlation (r)"
    ws.Range("I3").Value = r_h
    ws.Range("J3").Value = r_p
    
    ws.Range("H4").Value = "RMSE"
    ws.Range("I4").Value = RMSE_H
    ws.Range("J4").Value = RMSE_P
    
    ws.Range("H5").Value = "MBE"
    ws.Range("I5").Value = MBE_H
    ws.Range("J5").Value = MBE_P
    
    ws.Range("H6").Value = "NSE"
    ws.Range("I6").Value = NSE_H
    ws.Range("J6").Value = NSE_P
    
    ws.Range("H7").Value = "R²"
    ws.Range("I7").Value = r2_h
    ws.Range("J7").Value = r2_p
    
    '==============================
    ' DELETE OLD CHARTS
    '==============================
    Dim ch As ChartObject
    For Each ch In ws.ChartObjects
        ch.Delete
    Next ch
    
    '==============================
    ' SCATTER PLOT 1 (H vs PM)
    '==============================
    Dim ch1 As ChartObject
    Set ch1 = ws.ChartObjects.Add(Left:=50, Top:=350, Width:=400, Height:=300)
    
    With ch1.Chart
        .ChartType = xlXYScatter
        .SeriesCollection.NewSeries
        .SeriesCollection(1).XValues = ws.Range("B2:B" & lastRow)
        .SeriesCollection(1).Values = ws.Range("C2:C" & lastRow)
        .SeriesCollection(1).Name = "Hargreaves vs FAO-PM"
        
        .HasTitle = True
        .ChartTitle.Text = "Hargreaves vs FAO-PM"
        
        .SeriesCollection(1).Trendlines.Add
        .SeriesCollection(1).Trendlines(1).DisplayEquation = True
        .SeriesCollection(1).Trendlines(1).DisplayRSquared = True
    End With
    
    '==============================
    ' SCATTER PLOT 2 (PT vs PM)
    '==============================
    Dim ch2 As ChartObject
    Set ch2 = ws.ChartObjects.Add(Left:=500, Top:=350, Width:=400, Height:=300)
    
    With ch2.Chart
        .ChartType = xlXYScatter
        .SeriesCollection.NewSeries
        .SeriesCollection(1).XValues = ws.Range("B2:B" & lastRow)
        .SeriesCollection(1).Values = ws.Range("D2:D" & lastRow)
        .SeriesCollection(1).Name = "Priestley-Taylor vs FAO-PM"
        
        .HasTitle = True
        .ChartTitle.Text = "Priestley-Taylor vs FAO-PM"
        
        .SeriesCollection(1).Trendlines.Add
        .SeriesCollection(1).Trendlines(1).DisplayEquation = True
        .SeriesCollection(1).Trendlines(1).DisplayRSquared = True
    End With
    
    '==============================
    ' ERROR CALCULATION
    '==============================
    ws.Range("E1").Value = "Error_H"
    ws.Range("F1").Value = "Error_P"
    
    For i = 2 To lastRow
        ws.Cells(i, 5).Value = ws.Cells(i, 3) - ws.Cells(i, 2)
        ws.Cells(i, 6).Value = ws.Cells(i, 4) - ws.Cells(i, 2)
    Next i
    
    '==============================
    ' ERROR PLOT
    '==============================
    Dim ch3 As ChartObject
    Set ch3 = ws.ChartObjects.Add(Left:=950, Top:=350, Width:=450, Height:=300)
    
    With ch3.Chart
        .ChartType = xlLine
        
        .SeriesCollection.NewSeries
        .SeriesCollection(1).XValues = ws.Range("A2:A" & lastRow)
        .SeriesCollection(1).Values = ws.Range("E2:E" & lastRow)
        .SeriesCollection(1).Name = "Hargreaves Error"
        
        .SeriesCollection.NewSeries
        .SeriesCollection(2).XValues = ws.Range("A2:A" & lastRow)
        .SeriesCollection(2).Values = ws.Range("F2:F" & lastRow)
        .SeriesCollection(2).Name = "Priestley-Taylor Error"
        
        .HasTitle = True
        .ChartTitle.Text = "Error Plot"
    End With

    MsgBox "? Full Statistical Analysis Completed for Sheet 02!", vbInformation

End Sub
