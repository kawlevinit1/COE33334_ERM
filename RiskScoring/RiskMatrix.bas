Sub CreateRiskMatrix_FinalScore_WithLegend()

    Dim ws As Worksheet
    Dim i As Integer, j As Integer
    Dim score As Integer
    Dim tempSheetName As String
    Dim wb As Workbook
    Set wb = ThisWorkbook

    ' ========== CREATE / CLEAR WORKSHEET ==========
	tempSheetName = "RiskMatrix"

	On Error Resume Next
	Set ws = wb.Worksheets(tempSheetName)
	On Error GoTo 0

' If sheet exists, delete it
If Not ws Is Nothing Then
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
	End If

' Create a new sheet
Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
ws.Name = tempSheetName

    ' ========== TITLE ==========
    ws.Range("B1:G1").Merge
    ws.Range("B1").Value = "Master Risk Matrix"
    With ws.Range("B1")
        .HorizontalAlignment = xlCenter
        .Font.Bold = True
        .Font.Size = 14
    End With

    ' ========== AXIS LABELS ==========
    ' Impact - Y axis (Column A)
    ws.Range("A3:A7").Merge
    ws.Range("A3").Value = "Impact"
    ws.Range("A3").Orientation = 90
    ws.Range("A3").HorizontalAlignment = xlCenter
    ws.Range("A3").VerticalAlignment = xlCenter

    ' Likelihood - X axis
    ws.Range("C9:G9").Merge
    ws.Range("C9").Value = "Likelihood"
    ws.Range("C9").HorizontalAlignment = xlCenter
    ws.Range("C9").Font.Bold = True

    ' ========== LIKELIHOOD NUMBERS ==========
    For i = 1 To 5
        ws.Cells(8, 2 + i).Value = i
        ws.Cells(8, 2 + i).HorizontalAlignment = xlCenter
        ws.Cells(8, 2 + i).Font.Bold = True
    Next i

    ' ========== IMPACT NUMBERS + MATRIX CELLS ==========
    For j = 1 To 5

        ' Impact numbers (Column B)
        ws.Cells(8 - j, 2).Value = j
        ws.Cells(8 - j, 2).HorizontalAlignment = xlCenter
        ws.Cells(8 - j, 2).Font.Bold = True

        ' Matrix grid (Columns C:G)
        For i = 1 To 5
            
            score = i * j
            
            With ws.Cells(8 - j, 2 + i)
                
                .Value = score
                .HorizontalAlignment = xlCenter
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous

                ' ======== SCORE-ONLY COLOR RULE =========
                Select Case score
                    Case 1 To 5
                        .Interior.Color = RGB(144, 238, 144)   ' Green (Low)
                    Case 6 To 10
                        .Interior.Color = RGB(255, 255, 102)   ' Yellow (Medium)
                    Case Is > 10
                        .Interior.Color = RGB(255, 102, 102)   ' Red (High)
                End Select

            End With
        
        Next i
    Next j

    ' ========== SET MATRIX CELL SIZE ==========
    ws.Columns("C:G").ColumnWidth = 10
    ws.Rows("3:7").RowHeight = 28

    ' ========== LEGEND ==========
    
    ws.Range("J3").Value = "Legend"
    ws.Range("J3").Font.Bold = True
    ws.Range("J3").Font.Size = 12

    ' Headers
    ws.Range("J4").Value = "Color Code"
    ws.Range("K4").Value = "Score"
    ws.Range("L4").Value = "Option 2"

    ws.Range("J4:L4").Font.Bold = True
    ws.Range("J4:L4").Interior.Color = RGB(128, 128, 128)
    ws.Range("J4:L4").Font.Color = RGB(255, 255, 255)
    
   ' FORCE TEXT FORMAT FOR SCORE COLUMNS
    ws.Range("K5:L7").NumberFormat = "@"

    ' High Row
    ws.Range("J5").Value = "High"
    ws.Range("J5").Interior.Color = RGB(255, 102, 102)
    ws.Range("K5").Value = "> 10"
    ws.Range("L5").Value = "> 12"

    ' Medium Row
    ws.Range("J6").Value = "Medium"
    ws.Range("J6").Interior.Color = RGB(255, 255, 102)
    ws.Range("K6").Value = "6-10"
    ws.Range("L6").Value = "5-12"

    ' Low Row
    ws.Range("J7").Value = "Low"
    ws.Range("J7").Interior.Color = RGB(144, 238, 144)
    ws.Range("K7").Value = "1-5"
    ws.Range("L7").Value = "1-4"

    ' ========== FINAL FORMATTING ==========
    
    ws.Range("A1:L12").Font.Name = "Calibri"
    ws.Range("A1:L12").Font.Size = 10

End Sub
