Sub SortAndColorEntireRows()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim i As Long
    Dim riskScore As Double
    
    Set ws = ThisWorkbook.Sheets("Survey - Results")
    
    ' Find last row and last column
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    
    ' Sort entire rows by Risk Score descending
    ' ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Sort _
        'Key1:=ws.Range("BF"), Order1:=xlDescending, Header:=xlNo
    
    ' Write High/Moderate/Low and apply color in column A
    For i = 3 To lastRow
        riskScore = ws.Cells(i, "BF").Value
        
        If riskScore < 5 Then
            ws.Cells(i, "BG").Value = "Low"
            ws.Cells(i, "BG").Interior.Color = RGB(0, 255, 0) ' Green
        ElseIf riskScore >= 6 And riskScore <= 11 Then
            ws.Cells(i, "BG").Value = "Moderate"
            ws.Cells(i, "BG").Interior.Color = RGB(255, 255, 0) ' Yellow
        ElseIf riskScore > 11 Then
            ws.Cells(i, "BG").Value = "High"
            ws.Cells(i, "BG").Interior.Color = RGB(255, 0, 0) ' Red
        End If
    Next i
End Sub
