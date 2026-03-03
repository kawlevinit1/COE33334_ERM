Option Explicit

'===========================================================
' Removes all zero-width Unicode characters + cleans spaces
'===========================================================
Function CleanUnicode(ByVal s As String) As String
    Dim badChars As Variant, c As Variant
    
    ' Full list of known invisible chars
    
    badChars = Array(ChrW(&H200B), ChrW(&H200C), ChrW(&H200D), ChrW(&H2060), ChrW(&HFEFF), ChrW(&H202C), ChrW(&H202D), ChrW(&H202E))
        
    
    ' Remove all invisible characters
    For Each c In badChars
        s = Replace(s, c, "")
    Next c
    
    ' Convert non-breaking space to normal space
    s = Replace(s, ChrW(&HA0), " ")
    
    ' Remove ASCII control chars
    s = Application.WorksheetFunction.Clean(s)
    
    ' Normalize multiple spaces
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    
    CleanUnicode = Trim(s)
End Function
'===========================================================


Sub Macro1(sheetName As String, outputPath As String)
'Sub Macro1()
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
    ' OPEN EXTERNAL WORKBOOK
    '---------------------------------------
  '  Dim filePath As String, sheetName As String, outputPath As String
  '  filePath = "C:\Users\AjayParande\Desktop\HeatMa\Book1.xlsx"
  '  sheetName = "Sheet1"
  '  outputPath = "C:\Users\AjayParande\Desktop\HeatMa\chart.png"

   ' Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=False)



    Set wb = This.Workbook
    Set src = wb.Worksheets(sheetName)

    '---------------------------------------
    ' NEW SHEET + CHART
    '---------------------------------------
    Set ws = wb.Worksheets.Add(After:=src)
    Set cht = ws.Shapes.AddChart2(240, xlXYScatter).Chart

    Set chartObj = ws.ChartObjects(1)
    chartObj.Width = 500
    chartObj.Height = 280
    chartObj.Top = 10
    chartObj.Left = 300

    '---------------------------------------
    ' ADD SERIES
    '---------------------------------------
    Set ser = cht.SeriesCollection.NewSeries
    With ser
        .XValues = src.Range("C2:C16")
        .Values = src.Range("D2:D16")
    End With

    '---------------------------------------
    ' DELETE GRIDLINES
    '---------------------------------------
    On Error Resume Next
    cht.Axes(xlValue).MajorGridlines.Delete
    cht.Axes(xlCategory).MajorGridlines.Delete
    On Error GoTo 0

    '---------------------------------------
    ' DATA LABELS
    '---------------------------------------
    Set lblRange = src.Range("B2:B16")
    ptCount = ser.Points.Count
    If lblRange.Rows.Count < ptCount Then ptCount = lblRange.Rows.Count

    Dim XArr() As Double, YArr() As Double
    ReDim XArr(1 To ptCount)
    ReDim YArr(1 To ptCount)

    For i = 1 To ptCount
        XArr(i) = src.Range("C" & (i + 1)).Value
        YArr(i) = src.Range("D" & (i + 1)).Value

        With ser.Points(i)
            .HasDataLabel = True
            .DataLabel.Text = CStr(lblRange.Cells(i, 1).Value)
            .DataLabel.Format.TextFrame2.WordWrap = msoFalse
        End With
    Next i

    '---------------------------------------
    ' AXIS SCALE VALUES
    '---------------------------------------
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    xMin = cht.Axes(xlCategory).MinimumScale
    xMax = cht.Axes(xlCategory).MaximumScale
    yMin = cht.Axes(xlValue).MinimumScale
    yMax = cht.Axes(xlValue).MaximumScale

    '---------------------------------------
    ' LABEL ALIGNMENT
    '---------------------------------------
    Dim j As Long, groupCount As Long
    Dim pointX As Double, pointY As Double
    Dim offsetLeft As Long: offsetLeft = 5

    For i = 1 To ptCount

        groupCount = 0
        For j = 1 To ptCount
            If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then
                groupCount = groupCount + 1
            End If
        Next j

        pointX = cht.PlotArea.InsideLeft + ((XArr(i) - xMin) / (xMax - xMin)) * cht.PlotArea.InsideWidth
        pointY = cht.PlotArea.InsideTop + cht.PlotArea.InsideHeight - ((YArr(i) - yMin) / (yMax - yMin)) * cht.PlotArea.InsideHeight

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
    ' UNIQUE CATEGORIES WITH ZERO-WIDTH CHARACTER CLEANING
    '===============================================================
    Dim rawVal As String, normKey As String
    Dim catDict As Object: Set catDict = CreateObject("Scripting.Dictionary")
    Dim displayDict As Object: Set displayDict = CreateObject("Scripting.Dictionary")
    Dim usedColors As Object: Set usedColors = CreateObject("Scripting.Dictionary")
    Dim assignedColor As Long
    Dim nextColorIndex As Long: nextColorIndex = 1

    For i = 1 To ptCount

        ' *** CLEAN CATEGORY SAFELY ***
        rawVal = CleanUnicode(CStr(src.Range("A" & (i + 1)).Value))

        If rawVal = "" Then rawVal = "(blank)"

        normKey = LCase(rawVal)

        ' Add unique category with no duplicate colors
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

        ' Apply color to point + label
        ser.Points(i).Format.Fill.ForeColor.RGB = catDict(normKey)
        ser.Points(i).MarkerBackgroundColor = RGB(0, 0, 0)
        ser.Points(i).MarkerForegroundColor = RGB(0, 0, 0)

        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = catDict(normKey)
        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Bold = msoTrue
    Next i

     '=====================================================================
    ' NEW LEGEND — TABLE (one textbox per row) — uses cleaned unique keys
    '=====================================================================
    Dim catKey As Variant
    ' Suggested sizes (balanced)
    Dim circleDiam As Single: circleDiam = 12        ' circle size
    Dim gapCircleText As Single: gapCircleText = 8   ' gap between circle and text
    Dim rowH As Single: rowH = 24                    ' row height
    Dim fontSizeLegend As Single: fontSizeLegend = 12
    Dim textColWidth As Single: textColWidth = 180

    Dim col1W As Single: col1W = circleDiam + 10     ' room for circle + padding
    Dim col2W As Single: col2W = textColWidth
    Dim tableW As Single: tableW = col1W + col2W + 5
    Dim headerH As Single: headerH = 26
    Dim totalRows As Long: totalRows = catDict.Count

    Dim boxLeft As Single, boxTop As Single
    boxLeft = chartObj.Left - 240
    boxTop = chartObj.Top + 10

    Dim borderShape As Shape
    Set borderShape = ws.Shapes.AddShape(msoShapeRectangle, boxLeft, boxTop, tableW, headerH + totalRows * rowH)
    borderShape.Name = "Legend_Border"
    borderShape.Fill.Visible = msoFalse
    borderShape.Line.ForeColor.RGB = RGB(120, 120, 120)

    ' HEADER
    Dim hdr As Shape
    Set hdr = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft + 2, boxTop + 2, tableW - 4, headerH - 4)
    hdr.Name = "Legend_Header"
    With hdr.TextFrame2
        .TextRange.Text = src.Range("A1").Value
        .TextRange.Font.Size = 14
        .TextRange.Font.Bold = msoTrue
        .MarginLeft = 6
        .MarginTop = 2
    End With

    Dim hdrLine As Shape
    Set hdrLine = ws.Shapes.AddLine(boxLeft, boxTop + headerH, boxLeft + tableW, boxTop + headerH)
    hdrLine.Line.ForeColor.RGB = RGB(150, 150, 150)
    hdrLine.Line.Weight = 0.9

    ' BUILD ROWS — 1 circle + 1 textbox + grid line per row
    Dim rowTop As Single
    rowTop = boxTop + headerH

    Dim shpCircle As Shape
    Dim shpText As Shape
    Dim r As Long: r = 0

    For Each catKey In catDict.Keys
        r = r + 1

        ' CIRCLE
        Set shpCircle = ws.Shapes.AddShape(msoShapeOval, boxLeft + 6, rowTop + (rowH - circleDiam) / 2, circleDiam, circleDiam)
        shpCircle.Fill.ForeColor.RGB = catDict(catKey)
        shpCircle.Line.Visible = msoTrue
        shpCircle.Line.ForeColor.RGB = RGB(80, 80, 80)
        shpCircle.Name = "Legend_Circle_" & r

        ' LABEL TEXTBOX (one textbox per row ensures perfect alignment)
        Set shpText = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft + col1W + gapCircleText, rowTop + 2, col2W - 6, rowH - 4)
        shpText.Name = "Legend_Text_" & r
        With shpText.TextFrame2
            .TextRange.Text = displayDict(catKey)
            .TextRange.Font.Size = fontSizeLegend
            .TextRange.Font.Bold = msoTrue
            .MarginLeft = 2
            .MarginTop = 1
            .MarginBottom = 1
            .AutoSize = msoAutoSizeNone
            .VerticalAnchor = msoAnchorMiddle
        End With

        ' ROW DIVIDER LINE
        Dim rowLine As Shape
        Set rowLine = ws.Shapes.AddLine(boxLeft, rowTop + rowH, boxLeft + tableW, rowTop + rowH)
        rowLine.Line.ForeColor.RGB = RGB(170, 170, 170)
        rowLine.Line.Weight = 0.75

        rowTop = rowTop + rowH
    Next catKey

    '---------------------------------------
    ' CHART TITLE
    '---------------------------------------
    cht.HasTitle = True
    cht.ChartTitle.Text = "RPA data"

    '---------------------------------------
    ' HEATMAP GRADIENT BACKGROUND
    '---------------------------------------
    cht.Parent.Activate: chartObj.Activate: DoEvents

   With cht.PlotArea.Format.Fill
    'Initialize a two-color gradient (must be done first)
    .TwoColorGradient msoGradientDiagonalDown, 1

    With .GradientStops
        'Modify existing 2 stops
        .Item(1).Color.RGB = RGB(0, 255, 0)
        .Item(1).Position = 0

        .Item(2).Color.RGB = RGB(255, 255, 0)
        .Item(2).Position = 0.5

        'Add the 3rd stop (red)
        .Insert RGB(255, 0, 0), 1
    End With

    .GradientAngle = 315
End With



    chartObj.Chart.FullSeriesCollection(1).LeaderLines.Format.Line.Visible = msoFalse

    '---------------------------------------
    ' EXPORT CHART
    '---------------------------------------
    chartObj.Chart.Export Filename:=outputPath, FilterName:="PNG"

    '---------------------------------------
    ' EXPORT FULL LEGEND TABLE (group ? copy ? paste into temp chart ? export)
    '---------------------------------------
    Dim legendShapes As New Collection
    Dim s As Shape

    ' Collect shapes inside legend bounding box
    For Each s In ws.Shapes
        If s.Left >= boxLeft - 2 And s.Left <= boxLeft + tableW + 5 _
           And s.Top >= boxTop - 2 And s.Top <= boxTop + borderShape.Height + 5 Then
            legendShapes.Add s
        End If
    Next s

    ' Convert collection to array & export
    If legendShapes.Count > 0 Then
        Dim arr() As Variant
        ReDim arr(1 To legendShapes.Count)
        Dim idx As Long
        idx = 1
        For Each s In legendShapes
            arr(idx) = s.Name
            idx = idx + 1
        Next s

        ' Group
        Dim legendGroup As Shape
        Set legendGroup = ws.Shapes.Range(arr).Group

        ' Copy as picture and paste into temp chart then export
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

        ' Cleanup
        tempChart.Delete
        legendGroup.Ungroup
    End If

    wb.Save

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Chart and legend exported to:" & vbCrLf & outputPath & vbCrLf & legendPath, vbInformation

End Sub




