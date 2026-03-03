Function CleanText(txt As String) As String
    Dim s As String: s = CStr(txt)

    ' Remove zero-width characters
    Dim z As Variant
    Dim zChars As Variant
    zChars = Array( _
        ChrW(&H200B), ChrW(&H200C), ChrW(&H200D), ChrW(&H200E), ChrW(&H200F), _
        ChrW(&H202A), ChrW(&H202B), ChrW(&H202C), ChrW(&H202D), ChrW(&H202E), _
        ChrW(&HFEFF), ChrW(&H2060), ChrW(&H180E))

    For Each z In zChars
        s = Replace(s, z, "")
    Next z

    ' Remove control characters (0–31)
    Dim i As Long
    For i = 0 To 31
        s = Replace(s, Chr(i), "")
    Next i

    ' Normalize whitespace
    s = Replace(s, Chr(160), " ")
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")

    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    CleanText = Trim(s)
End Function

Sub HeatMapMacro(sheetName As String, outputPath As String)
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim src As Worksheet
    Dim cht As Chart
    Dim ser As Series
    Dim lblRange As Range
    Dim i As Long, ptCount As Long
    Dim chartObj As ChartObject

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    '---------------------------------------
    ' WORKBOOK + SOURCE SHEET
    '---------------------------------------
    Set wb = ThisWorkbook
    Set src = wb.Worksheets(sheetName)

    '---------------------------------------
    ' NEW SHEET + CHART
    '---------------------------------------
    Set src = wb.Worksheets(sheetName)
    tempSheetName = "HeatMap - Inherent All Risks"
    
    	On Error Resume Next
	Set ws = wb.Worksheets(tempSheetName)
	On Error GoTo 0

	If Not ws Is Nothing Then
    	Application.DisplayAlerts = False
    	ws.Delete
    	Application.DisplayAlerts = True
	End If

	' Create a new sheet
	Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
	ws.Name = tempSheetName

    Set cht = ws.Shapes.AddChart2(240, xlXYScatter).Chart

    Set chartObj = ws.ChartObjects(1)
    chartObj.Width = 1200
    chartObj.Height = 500
    chartObj.Top = 10
    chartObj.Left = 300

    '---------------------------------------
    ' ADD SERIES
    '---------------------------------------
    lastRow = src.Cells(src.Rows.Count, "F").End(xlUp).Row

    Set ser = cht.SeriesCollection.NewSeries
    With ser
        .XValues = src.Range("F2:F" & lastRow)
        .Values = src.Range("G2:G" & lastRow)
    End With

    '---------------------------------------
    ' DELETE GRIDLINES
    '---------------------------------------
    On Error Resume Next
    cht.Axes(xlValue).MajorGridlines.Delete
    cht.Axes(xlCategory).MajorGridlines.Delete
    On Error GoTo 0

   With cht.Axes(xlCategory)
	.HasTitle = True
	.AxisTitle.Text = "Impact"
   End With
  With cht.Axes(xlValue)
	.HasTitle = True
	.AxisTitle.Text = "Likelihood"
   End With
  
    '---------------------------------------
    ' DATA LABELS
    '---------------------------------------
    Set lblRange = src.Range("C2:C" & lastRow)
    ptCount = ser.Points.Count
    If lblRange.Rows.Count < ptCount Then ptCount = lblRange.Rows.Count

    Dim XArr() As Double, YArr() As Double
    ReDim XArr(1 To ptCount)
    ReDim YArr(1 To ptCount)

    For i = 1 To ptCount
        XArr(i) = src.Range("F" & (i + 1)).Value
        YArr(i) = src.Range("G" & (i + 1)).Value

        ' Clean Label (Column B)
        ser.Points(i).HasDataLabel = True
        ser.Points(i).DataLabel.Text = CleanText(src.Range("C" & (i + 1)).Value)
        ser.Points(i).DataLabel.Format.TextFrame2.WordWrap = msoFalse
    Next i

    '---------------------------------------
    ' AXIS SCALE + PLOT DIMENSIONS
    '---------------------------------------
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    xMin = cht.Axes(xlCategory).MinimumScale
    xMax = cht.Axes(xlCategory).MaximumScale
    yMin = cht.Axes(xlValue).MinimumScale
    yMax = cht.Axes(xlValue).MaximumScale

    Dim plotLeft As Double, plotTop As Double, plotWidth As Double, plotHeight As Double
    plotLeft = cht.PlotArea.InsideLeft
    plotTop = cht.PlotArea.InsideTop
    plotWidth = cht.PlotArea.InsideWidth
    plotHeight = cht.PlotArea.InsideHeight

    '---------------------------------------
    ' LABEL LEFT ALIGNMENT
    '---------------------------------------
    Dim j As Long, groupCount As Long
    Dim pointX As Double, pointY As Double
    Dim offsetLeft As Long: offsetLeft = 5

    For i = 1 To ptCount
        groupCount = 0

        For j = 1 To ptCount
            If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then groupCount = groupCount + 1
        Next j

        pointX = plotLeft + ((XArr(i) - xMin) / (xMax - xMin)) * plotWidth
        pointY = plotTop + plotHeight - ((YArr(i) - yMin) / (yMax - yMin)) * plotHeight

        If groupCount = 1 Then
            With ser.Points(i).DataLabel
                .Left = pointX - .Width - offsetLeft
                .Top = pointY - (.Height / 2)
            End With

        Else
            Dim indexInGroup As Long, offsetY As Double
            indexInGroup = 0

            For j = 1 To ptCount
                If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then
                    indexInGroup = indexInGroup + 1
                    offsetY = (indexInGroup - (groupCount + 1) / 2) * 12

                    With ser.Points(j).DataLabel
                        .Left = pointX - .Width - offsetLeft
                        .Top = pointY + offsetY
                    End With
                End If
            Next j
        End If
    Next i

    '===============================================================
    ' CATEGORY CLEANING — COLUMN A (with full zero-width removal)
    '===============================================================
    Dim rawVal As String, normKey As String
    Dim catDict As Object: Set catDict = CreateObject("Scripting.Dictionary")
    Dim displayDict As Object: Set displayDict = CreateObject("Scripting.Dictionary")
    Dim usedColors As Object: Set usedColors = CreateObject("Scripting.Dictionary")
    Dim assignedColor As Long
    Dim nextColorIndex As Long: nextColorIndex = 1

    For i = 1 To ptCount

        ' Clean Column A text fully
        rawVal = CleanText(src.Range("B" & (i + 1)).Value)

        normKey = LCase(rawVal)
        If normKey = "" Then normKey = "(blank)"

        If Not catDict.Exists(normKey) Then

            Do
                assignedColor = RGB( _
                    (nextColorIndex * 53) Mod 255, _
                    (nextColorIndex * 97) Mod 255, _
                    (nextColorIndex * 181) Mod 255)
                nextColorIndex = nextColorIndex + 1
            Loop While usedColors.Exists(CStr(assignedColor))

            usedColors.Add CStr(assignedColor), True
            catDict.Add normKey, assignedColor
            displayDict.Add normKey, rawVal
        End If

        ' Apply colors
        ser.Points(i).Format.Fill.ForeColor.RGB = catDict(normKey)
        ser.Points(i).MarkerBackgroundColor = RGB(0, 0, 0)
        ser.Points(i).MarkerForegroundColor = RGB(0, 0, 0)

        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = catDict(normKey)
        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Bold = msoTrue
    Next i

    '=====================================================================
    ' DRAW LEGEND TABLE
    '=====================================================================
    Dim catKey As Variant
    Dim circleDiam As Single: circleDiam = 12
    Dim gapCircleText As Single: gapCircleText = 8
    Dim rowH As Single: rowH = 24
    Dim fontSizeLegend As Single: fontSizeLegend = 11
    Dim textColWidth As Single: textColWidth = 180
    Dim col1W As Single: col1W = circleDiam + 10
    Dim col2W As Single: col2W = textColWidth
    Dim tableW As Single: tableW = col1W + col2W + 5
    Dim headerH As Single: headerH = 26
    Dim totalRows As Long: totalRows = catDict.Count

    Dim boxLeft As Single, boxTop As Single
    boxLeft = chartObj.Left - 240
    boxTop = chartObj.Top + 10

    Dim borderShape As Shape
    Set borderShape = ws.Shapes.AddShape(msoShapeRectangle, boxLeft, boxTop, tableW, headerH + totalRows * rowH)
    borderShape.Fill.Visible = msoFalse
    borderShape.Line.ForeColor.RGB = RGB(120, 120, 120)

    ' HEADER
    Dim hdr As Shape
    Set hdr = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft + 2, boxTop + 2, tableW - 4, headerH - 4)
    With hdr.TextFrame2
        .TextRange.Text = "Risk Pillar"
        .TextRange.Font.Size = 11
        .TextRange.Font.Bold = msoTrue
    End With

    Dim hdrLine As Shape
    Set hdrLine = ws.Shapes.AddLine(boxLeft, boxTop + headerH, boxLeft + tableW, boxTop + headerH)
    hdrLine.Line.ForeColor.RGB = RGB(150, 150, 150)

    Dim rowTop As Single: rowTop = boxTop + headerH
    Dim shpCircle As Shape, shpText As Shape
    Dim r As Long: r = 0

    For Each catKey In catDict.Keys
        r = r + 1

        Set shpCircle = ws.Shapes.AddShape(msoShapeOval, boxLeft + 6, rowTop + (rowH - circleDiam) / 2, circleDiam, circleDiam)
        shpCircle.Fill.ForeColor.RGB = catDict(catKey)
        shpCircle.Line.ForeColor.RGB = RGB(80, 80, 80)

        Set shpText = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft + col1W + gapCircleText, rowTop + 2, col2W - 6, rowH - 4)
        shpText.TextFrame2.TextRange.Text = displayDict(catKey)
        shpText.TextFrame2.TextRange.Font.Size = fontSizeLegend
        shpText.TextFrame2.TextRange.Font.Bold = msoTrue

        Dim rowLine As Shape
        Set rowLine = ws.Shapes.AddLine(boxLeft, rowTop + rowH, boxLeft + tableW, rowTop + rowH)
        rowLine.Line.ForeColor.RGB = RGB(170, 170, 170)

        rowTop = rowTop + rowH
    Next catKey

    '---------------------------------------
    ' CHART TITLE
    '---------------------------------------
    cht.HasTitle = True
    cht.ChartTitle.Text = "Risk Assessment Matrix- All 15 Risks"

    '---------------------------------------
    ' GRADIENT HEATMAP
    '---------------------------------------
    cht.Parent.Activate: chartObj.Activate: DoEvents

    With cht.PlotArea.Format.Fill
        .TwoColorGradient msoGradientDiagonalDown, 1

        With .GradientStops
            .Item(1).Color.RGB = RGB(0, 255, 0)
            .Item(1).Position = 0

            .Item(2).Color.RGB = RGB(255, 255, 0)
            .Item(2).Position = 0.5

            .Insert RGB(255, 0, 0), 1
        End With

        .GradientAngle = 315
    End With

    chartObj.Chart.FullSeriesCollection(1).LeaderLines.Format.Line.Visible = msoFalse

    '---------------------------------------
    ' EXPORT
    '---------------------------------------
   Dim legendPath As String
   legendPath = Replace(outputPath, ".png", "_legend.png")
   chrtObj.Chart.Export Filename:=legendPath, FilterName:="PNG"

    chartObj.Chart.Export Filename:=outputPath, FilterName:="PNG"

    wb.Save

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True


 End Sub


