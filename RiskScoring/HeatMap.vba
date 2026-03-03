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

Sub HeatMapMacro(sheetName As String, outputPath As String, chartWidth As Double, chartHeight As Double)
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim src As Worksheet
    Dim cht As Chart
    Dim ser As Series
    Dim lblRange As Range
    Dim i As Long, ptCount As Long
    Dim chartObj As ChartObject
    Dim catKey As Variant

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wb = ThisWorkbook
    Set src = wb.Worksheets(sheetName)

    '---------------------------------------
    ' Create / Reset Sheet
    '---------------------------------------
    Dim tempSheetName As String
    tempSheetName = "HeatMap - Inherent All Risks"
    On Error Resume Next
    Set ws = wb.Worksheets(tempSheetName)
    If Not ws Is Nothing Then ws.Delete
    On Error GoTo 0
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = tempSheetName

    Set cht = ws.Shapes.AddChart2(240, xlXYScatter).Chart
    Set chartObj = ws.ChartObjects(1)
    chartObj.Width = chartWidth
    chartObj.Height = chartHeight
    chartObj.Top = 10
    chartObj.Left = 300

    '---------------------------------------
    ' Add Series
    '---------------------------------------
    Dim lastRow As Long
    lastRow = src.Cells(src.Rows.Count, "F").End(xlUp).Row
    Set ser = cht.SeriesCollection.NewSeries
    With ser
        .XValues = src.Range("F2:F" & lastRow)
        .Values = src.Range("G2:G" & lastRow)
    End With

    '---------------------------------------
    ' Axis Titles & Gridlines
    '---------------------------------------
    On Error Resume Next
    cht.Axes(xlValue).MajorGridlines.Delete
    cht.Axes(xlCategory).MajorGridlines.Delete
    On Error GoTo 0

    With cht.Axes(xlCategory)
        .HasTitle = True
        .AxisTitle.Text = "Impact"
        .MajorUnit = 1
    End With
    With cht.Axes(xlValue)
        .HasTitle = True
        .AxisTitle.Text = "Likelihood"
        .MajorUnit = 1
    End With

    '---------------------------------------
    ' Data Labels & Color Assignment
    '---------------------------------------
    Dim XArr() As Double, YArr() As Double
    ReDim XArr(1 To lastRow - 1)
    ReDim YArr(1 To lastRow - 1)

    ' Safe color palette
    Dim safeColors As Variant
    safeColors = Array( _
        RGB(75, 0, 130), RGB(0, 0, 0), RGB(105, 105, 105), RGB(0, 0, 139), _
        RGB(123, 31, 162), RGB(135, 206, 235), _
        RGB(72, 61, 139))

    ' Dictionary for category -> color
    Dim labelColorDict As Object
    Set labelColorDict = CreateObject("Scripting.Dictionary")
    Dim colorIndex As Long: colorIndex = 0

    ' Identify Legal / Regulatory group
    Dim legalKey As String: legalKey = "(legal)"
    Dim regKey As String: regKey = "(regulatory)"
    Dim legalRegColor As Long: legalRegColor = RGB(255, 105, 180) ' pinkish red

    ptCount = ser.Points.Count

    For i = 1 To ptCount
        XArr(i) = src.Range("F" & (i + 1)).Value
        YArr(i) = src.Range("G" & (i + 1)).Value

        catKey = LCase(CleanText(src.Range("B" & (i + 1)).Value))
        If catKey = "" Then catKey = "(blank)"

        ' Assign same color for Legal / Regulatory
        If InStr(catKey, "legal") > 0 Or InStr(catKey, "regulatory") > 0 Then
            labelColorDict(catKey) = legalRegColor
        ElseIf Not labelColorDict.Exists(catKey) Then
            labelColorDict.Add catKey, safeColors(colorIndex Mod UBound(safeColors) + 1)
            colorIndex = colorIndex + 1
        End If

        ' Add data label
        ser.Points(i).HasDataLabel = True
        ' ---- ADD THIS BLOCK HERE ----
    	ser.Points(i).MarkerStyle = xlMarkerStyleCircle
    	ser.Points(i).MarkerSize = 5
    	ser.Points(i).MarkerBackgroundColor = RGB(0, 0, 0)
    	ser.Points(i).MarkerForegroundColor = RGB(0, 0, 0)
    	' --------------------------------
        ser.Points(i).DataLabel.Text = CleanText(src.Range("C" & (i + 1)).Value)
        ser.Points(i).DataLabel.Format.TextFrame2.WordWrap = msoFalse
        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = labelColorDict(catKey)
        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Bold = msoTrue
    Next i

    If ser.HasLeaderLines Then ser.LeaderLines.Delete

    '---------------------------------------
    ' Overflow-safe Label Positioning
    '---------------------------------------
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    Dim xRange As Double, yRange As Double
    xMin = cht.Axes(xlCategory).MinimumScale
    xMax = cht.Axes(xlCategory).MaximumScale
    yMin = cht.Axes(xlValue).MinimumScale
    yMax = cht.Axes(xlValue).MaximumScale
    xRange = xMax - xMin: If xRange = 0 Then xRange = 1
    yRange = yMax - yMin: If yRange = 0 Then yRange = 1

    Dim plotLeft As Double, plotTop As Double, plotWidth As Double, plotHeight As Double
    plotLeft = cht.PlotArea.InsideLeft
    plotTop = cht.PlotArea.InsideTop
    plotWidth = cht.PlotArea.InsideWidth
    plotHeight = cht.PlotArea.InsideHeight

    Dim j As Long, groupCount As Long
    Dim pointX As Double, pointY As Double
    Dim offsetLeft As Double: offsetLeft = 1
    Dim labelLeft As Double, labelTop As Double
    Dim labelLeft2 As Double, labelTop2 As Double
    Dim indexInGroup As Long, offsetY As Double

    cht.Parent.Activate
    chartObj.Activate
    DoEvents

    For i = 1 To ptCount
        groupCount = 0
        For j = 1 To ptCount
            If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then groupCount = groupCount + 1
        Next j

        pointX = plotLeft + ((XArr(i) - xMin) / xRange) * plotWidth
        pointY = plotTop + plotHeight - ((YArr(i) - yMin) / yRange) * plotHeight
        If pointX < 0 Then pointX = 0
        If pointX > 32767 Then pointX = 32767
        If pointY < 0 Then pointY = 0
        If pointY > 32767 Then pointY = 32767

        If groupCount = 1 Then
            labelLeft = pointX - Val(ser.Points(i).DataLabel.Width) - offsetLeft
            labelTop = pointY - Val(ser.Points(i).DataLabel.Height) / 2
            If labelLeft < 0 Then labelLeft = 0
            If labelTop < 0 Then labelTop = 0
            If labelLeft > 32767 Then labelLeft = 32767
            If labelTop > 32767 Then labelTop = 32767
            With ser.Points(i).DataLabel
                .Left = labelLeft
                .Top = labelTop
            End With
        Else
            indexInGroup = 0
            For j = 1 To ptCount
                If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then
                    indexInGroup = indexInGroup + 1
                    offsetY = (indexInGroup - (groupCount + 1) / 2) * 12
                    labelLeft2 = pointX - Val(ser.Points(j).DataLabel.Width) - offsetLeft
                    labelTop2 = pointY + offsetY
                    If labelLeft2 < 0 Then labelLeft2 = 0
                    If labelTop2 < 0 Then labelTop2 = 0
                    If labelLeft2 > 32767 Then labelLeft2 = 32767
                    If labelTop2 > 32767 Then labelTop2 = 32767
                    With ser.Points(j).DataLabel
                        .Left = labelLeft2
                        .Top = labelTop2
                    End With
                End If
            Next j
        End If
    Next i

    '---------------------------------------
    ' Chart Title & Gradient
    '---------------------------------------
    cht.HasTitle = True
    cht.ChartTitle.Text = "Risk Assessment Matrix- All 15 Risks"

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

    '---------------------------------------
    ' EXPORT CHART
    '---------------------------------------
    chartObj.Chart.Export Filename:=outputPath, FilterName:="PNG"

    '---------------------------------------
    ' LEGEND BASED ON DATA LABEL COLORS
    '---------------------------------------
    Dim displayDict As Object
    Set displayDict = CreateObject("Scripting.Dictionary")
    Dim displayText As String

    For i = 1 To ptCount
        displayText = Trim(src.Range("B" & (i + 1)).Value)
        If displayText <> "" Then
            catKey = LCase(CleanText(displayText))
            If Not displayDict.Exists(catKey) Then displayDict.Add catKey, displayText
        End If
    Next i

    ' Draw legend
    Dim circleDiam As Single: circleDiam = 12
    Dim gapCircleText As Single: gapCircleText = 8
    Dim rowH As Single: rowH = 24
    Dim fontSizeLegend As Single: fontSizeLegend = 11
    Dim textColWidth As Single: textColWidth = 180
    Dim col1W As Single: col1W = circleDiam + 10
    Dim col2W As Single: col2W = textColWidth
    Dim tableW As Single: tableW = col1W + col2W + 5
    Dim headerH As Single: headerH = 26
    Dim totalRows As Long: totalRows = displayDict.Count
    Dim boxLeft As Single, boxTop As Single
    boxLeft = chartObj.Left - 240
    boxTop = chartObj.Top + 10

    Dim borderShape As Shape
    Set borderShape = ws.Shapes.AddShape(msoShapeRectangle, boxLeft, boxTop, tableW, headerH + totalRows * rowH)
    borderShape.Fill.Visible = msoFalse
    borderShape.Line.ForeColor.RGB = RGB(120, 120, 120)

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
    Dim rowLine As Shape
    Dim r As Long: r = 0

    For Each catKey In displayDict.Keys
        r = r + 1
        Dim labelColor As Long
        labelColor = labelColorDict(catKey)
        Set shpCircle = ws.Shapes.AddShape(msoShapeOval, boxLeft + 6, rowTop + (rowH - circleDiam) / 2, circleDiam, circleDiam)
        shpCircle.Fill.ForeColor.RGB = labelColor
        shpCircle.Line.ForeColor.RGB = RGB(80, 80, 80)

        Set shpText = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft + col1W + gapCircleText, rowTop + 2, col2W - 6, rowH - 4)
        shpText.TextFrame2.TextRange.Text = displayDict(catKey)
        shpText.TextFrame2.TextRange.Font.Size = fontSizeLegend
        shpText.TextFrame2.TextRange.Font.Bold = msoTrue

        Set rowLine = ws.Shapes.AddLine(boxLeft, rowTop + rowH, boxLeft + tableW, rowTop + rowH)
        rowLine.Line.ForeColor.RGB = RGB(170, 170, 170)

        rowTop = rowTop + rowH
    Next catKey

    '---------------------------------------
    ' EXPORT FULL LEGEND
    '---------------------------------------
    Dim legendShapes As New Collection
    Dim s As Shape
    For Each s In ws.Shapes
        If s.Left >= boxLeft - 2 And s.Left <= boxLeft + tableW + 5 _
           And s.Top >= boxTop - 2 And s.Top <= boxTop + borderShape.Height + 5 Then
            legendShapes.Add s
        End If
    Next s

    If legendShapes.Count > 0 Then
        Dim arr() As Variant
        ReDim arr(1 To legendShapes.Count)
        Dim idx As Long: idx = 1
        For Each s In legendShapes
            arr(idx) = s.Name
            idx = idx + 1
        Next s

        Dim legendGroup As Shape
        Set legendGroup = ws.Shapes.Range(arr).Group

        legendGroup.CopyPicture Appearance:=xlScreen, Format:=xlPicture

        Dim tempChart As ChartObject
        Set tempChart = ws.ChartObjects.Add(Left:=legendGroup.Left, Top:=legendGroup.Top, _
                                            Width:=legendGroup.Width, Height:=legendGroup.Height)
        tempChart.Activate
        tempChart.Chart.Paste
        DoEvents

        Dim legendPath As String
        legendPath = Replace(outputPath, ".png", "_legend.png")
        tempChart.Chart.Export Filename:=legendPath, FilterName:="PNG"

        tempChart.Delete
        legendGroup.Ungroup
    End If

    wb.Save
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub