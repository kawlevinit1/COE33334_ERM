Option Explicit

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

'--------------------------------------- ' OPEN EXTERNAL WORKBOOK '---------------------------------------
 'Dim filePath As String, sheetName As String, outputPath As String
 'filePath = "C:\Users\AjayParande\Desktop\HeatMa\SampleData.xlsx"
 'sheetName = "FY25 ERM Survey"
 'outputPath = "C:\Users\AjayParande\Desktop\HeatMa\chart.png"
' Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=False)


    '---------------------------------------
    ' WORKBOOK + SOURCE SHEET
    '---------------------------------------
    Set wb = This.Workbook
   ' Set src = wb.Worksheets(sheetName)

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
        .XValues = src.Range("F2:F16")
        .Values = src.Range("G2:G16")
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
    Set lblRange = src.Range("C2:C16")
    ptCount = ser.Points.Count
    If lblRange.Rows.Count < ptCount Then ptCount = lblRange.Rows.Count

    Dim XArr() As Double, YArr() As Double
    ReDim XArr(1 To ptCount)
    ReDim YArr(1 To ptCount)

    For i = 1 To ptCount
        XArr(i) = src.Range("F" & (i + 1)).Value
        YArr(i) = src.Range("G" & (i + 1)).Value

        ' Clean Label (Column C)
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

    ' guard against zero range
    If xMax = xMin Then xMax = xMin + 1
    If yMax = yMin Then yMax = yMin + 1

    Dim plotLeft As Double, plotTop As Double, plotWidth As Double, plotHeight As Double
    plotLeft = cht.PlotArea.InsideLeft
    plotTop = cht.PlotArea.InsideTop
    plotWidth = cht.PlotArea.InsideWidth
    plotHeight = cht.PlotArea.InsideHeight

    ' ------------------------------
    ' TIGHT PROXIMITY: AUTO LEFT/RIGHT (Option C) + CLUSTER + COLLISION (limited)
    ' ------------------------------
    Dim pt As Point, lbl As DataLabel
    Dim px As Double, py As Double
    Dim paLeft As Double, paTop As Double, paRight As Double, paBottom As Double
    Dim gapMin As Double: gapMin = 5        ' preferred minimal gap from point
    Dim gapMax As Double: gapMax = 20       ' limit horizontal distance
    Dim maxHorShift As Double: maxHorShift = 24 ' absolute horizontal cap
    Dim maxVertShift As Double: maxVertShift = 10 ' max vertical shift from original point
    Dim bestLeft As Double, bestTop As Double
    Dim tryLeft As Double, tryTop As Double
    Dim score As Double, bestScore As Double

    ' arrays to hold label geometry for collision handling (1-based)
    Dim LLeft() As Double, LTop() As Double, LWidth() As Double, LHeight() As Double, OrigPointY() As Double
    ReDim LLeft(1 To ptCount)
    ReDim LTop(1 To ptCount)
    ReDim LWidth(1 To ptCount)
    ReDim LHeight(1 To ptCount)
    ReDim OrigPointY(1 To ptCount)

    ' Plot boundaries (absolute to chart plot area)
    paLeft = plotLeft
    paTop = plotTop
    paRight = paLeft + plotWidth
    paBottom = paTop + plotHeight

    ' compute base pixel Y for points
    For i = 1 To ptCount
        OrigPointY(i) = paTop + plotHeight - ((YArr(i) - yMin) / (yMax - yMin)) * plotHeight
    Next i

    ' Compute group counts for clusters
    Dim grpCount() As Long
    ReDim grpCount(1 To ptCount)
    Dim j As Long
    For i = 1 To ptCount
        grpCount(i) = 0
        For j = 1 To ptCount
            If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then grpCount(i) = grpCount(i) + 1
        Next j
    Next i

    ' Place labels - use narrow horizontal distances and keep labels close
    For i = 1 To ptCount
        Set pt = ser.Points(i)
        Set lbl = pt.DataLabel

        ' ensure label sizes available
        DoEvents
        LWidth(i) = lbl.Width
        LHeight(i) = lbl.Height

        ' compute point pixel coords
        px = paLeft + ((XArr(i) - xMin) / (xMax - xMin)) * plotWidth
        py = OrigPointY(i)

        ' If cluster of identical points, compute index and small vertical stacking
        If grpCount(i) > 1 Then
            Dim indexInGroup As Long: indexInGroup = 0
            For j = 1 To ptCount
                If XArr(j) = XArr(i) And YArr(j) = YArr(i) Then
                    indexInGroup = indexInGroup + 1
                    If j = i Then Exit For
                End If
            Next j
            ' stack spacing: keep small and limited so stack remains close
            Dim stackSpacing As Double
            stackSpacing = Application.Min(LHeight(i) + 2, maxVertShift) ' small spacing
            py = py + (indexInGroup - (grpCount(i) + 1) / 2) * stackSpacing
        End If

        ' Save original Y (for limiting nudges later)
        OrigPointY(i) = py

        ' Choose LEFT or RIGHT only (Option C): prefer the side with more room, but keep gap small
        bestScore = -1000000000000#

        ' compute available space on left & right
        Dim spaceLeft As Double, spaceRight As Double
        spaceLeft = px - paLeft
        spaceRight = paRight - px

        ' Candidate - RIGHT with minimal gap
        Dim candidateGap As Double
        candidateGap = Application.Min(gapMin, gapMax) ' start with small gap
        tryLeft = px + candidateGap
        tryTop = py - LHeight(i) / 2
        ' if label would exceed horizontal allowed range, allow small incremental gap up to gapMax
        If tryLeft + LWidth(i) > paRight Then
            ' not enough room with small gap -> compute if shifting closer to point helps (we're already close)
            tryLeft = px + Application.Min(gapMax, spaceRight - LWidth(i))
        End If
        ' clamp tryLeft within absolute caps near px (maxHorShift)
        If tryLeft - px > maxHorShift Then tryLeft = px + maxHorShift
        score = 0
        If tryLeft + LWidth(i) <= paRight Then score = score + 200
        If tryTop >= paTop And tryTop + LHeight(i) <= paBottom Then score = score + 100
        ' prefer smaller horizontal gap (closer to point)
        score = score - Abs(tryLeft - px)
        If score > bestScore Then bestScore = score: bestLeft = tryLeft: bestTop = tryTop

        ' Candidate - LEFT with minimal gap
        candidateGap = Application.Min(gapMin, gapMax)
        tryLeft = px - LWidth(i) - candidateGap
        tryTop = py - LHeight(i) / 2
        If tryLeft < paLeft Then
            tryLeft = px - LWidth(i) - Application.Min(gapMax, spaceLeft - LWidth(i))
        End If
        If px - tryLeft > maxHorShift Then tryLeft = px - maxHorShift - LWidth(i)
        score = 0
        If tryLeft >= paLeft Then score = score + 200
        If tryTop >= paTop And tryTop + LHeight(i) <= paBottom Then score = score + 100
        score = score - Abs(px - (tryLeft + LWidth(i)))
        If score > bestScore Then bestScore = score: bestLeft = tryLeft: bestTop = tryTop

        ' Final clamp so label stays inside plot
        If bestLeft < paLeft + 2 Then bestLeft = paLeft + 2
        If bestTop < paTop + 2 Then bestTop = paTop + 2
        If bestLeft + LWidth(i) > paRight - 2 Then bestLeft = paRight - LWidth(i) - 2
        If bestTop + LHeight(i) > paBottom - 2 Then bestTop = paBottom - LHeight(i) - 2

        ' Also ensure label vertical position doesn't drift too far from the point (tight proximity)
        If bestTop < OrigPointY(i) - maxVertShift Then bestTop = OrigPointY(i) - maxVertShift
        If bestTop > OrigPointY(i) + maxVertShift Then bestTop = OrigPointY(i) + maxVertShift

        ' Apply to label (store)
        lbl.Left = bestLeft
        lbl.Top = bestTop
        LLeft(i) = bestLeft
        LTop(i) = bestTop
    Next i

    ' ---------------------------
    ' COLLISION AVOIDANCE PASS (limited nudges)
    ' ---------------------------
    Dim iter As Long, maxIter As Long: maxIter = 20
    Dim overlapped As Boolean
    For iter = 1 To maxIter
        overlapped = False
        For i = 1 To ptCount - 1
            For j = i + 1 To ptCount
                Dim l1 As Double, t1 As Double, r1 As Double, b1 As Double
                Dim l2 As Double, t2 As Double, r2 As Double, b2 As Double
                l1 = LLeft(i): t1 = LTop(i): r1 = l1 + LWidth(i): b1 = t1 + LHeight(i)
                l2 = LLeft(j): t2 = LTop(j): r2 = l2 + LWidth(j): b2 = t2 + LHeight(j)

                ' Check overlap
                If Not (r1 < l2 Or r2 < l1 Or b1 < t2 Or b2 < t1) Then
                    ' They overlap — perform a small nudge but within maxVertShift from the original point
                    overlapped = True

                    Dim mid1 As Double, mid2 As Double, push As Double
                    mid1 = (t1 + b1) / 2
                    mid2 = (t2 + b2) / 2

                    ' small push proportional to overlap area but capped
                    push = Application.Min(((b1 - t1) + (b2 - t2)) / 6 + 1, 8)    ' small nudge

                    If mid1 <= mid2 Then
                        ' move i up and j down slightly
                        LTop(i) = Application.Max(paTop + 2, LTop(i) - push)
                        LTop(j) = Application.Min(paBottom - LHeight(j) - 2, LTop(j) + push)
                    Else
                        LTop(i) = Application.Min(paBottom - LHeight(i) - 2, LTop(i) + push)
                        LTop(j) = Application.Max(paTop + 2, LTop(j) - push)
                    End If

                    ' limit each label's vertical shift not to exceed maxVertShift from its OrigPointY
                    If LTop(i) < OrigPointY(i) - maxVertShift Then LTop(i) = OrigPointY(i) - maxVertShift
                    If LTop(i) > OrigPointY(i) + maxVertShift Then LTop(i) = OrigPointY(i) + maxVertShift
                    If LTop(j) < OrigPointY(j) - maxVertShift Then LTop(j) = OrigPointY(j) - maxVertShift
                    If LTop(j) > OrigPointY(j) + maxVertShift Then LTop(j) = OrigPointY(j) + maxVertShift

                    ' apply instantly to DataLabels so subsequent checks see updated positions
                    ser.Points(i).DataLabel.Top = LTop(i)
                    ser.Points(j).DataLabel.Top = LTop(j)
                End If
            Next j
        Next i

        If Not overlapped Then Exit For
    Next iter

    ' Apply final left/top (Left normally did not change during nudges)
    For i = 1 To ptCount
        ' final horizontal clamp
        If LLeft(i) < paLeft + 2 Then LLeft(i) = paLeft + 2
        If LLeft(i) + LWidth(i) > paRight - 2 Then LLeft(i) = paRight - LWidth(i) - 2
        ser.Points(i).DataLabel.Left = LLeft(i)
        ser.Points(i).DataLabel.Top = LTop(i)
    Next i

    ' ------------------------------
    ' CATEGORY CLEANING — COLUMN B
    ' ------------------------------
    Dim rawVal As String, normKey As String
    Dim catDict As Object: Set catDict = CreateObject("Scripting.Dictionary")
    Dim displayDict As Object: Set displayDict = CreateObject("Scripting.Dictionary")
    Dim usedColors As Object: Set usedColors = CreateObject("Scripting.Dictionary")
    Dim assignedColor As Long
    Dim nextColorIndex As Long: nextColorIndex = 1

    For i = 1 To ptCount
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
    Dim fontSizeLegend As Single: fontSizeLegend = 12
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
        .TextRange.Font.Size = 14
        .TextRange.Font.Bold = msoTrue
    End With

    Dim hdrLine As Shape
    Set hdrLine = ws.Shapes.AddLine(boxLeft, boxTop + headerH, boxLeft + tableW, boxTop + headerH)
    hdrLine.Line.ForeColor.RGB = RGB(150, 150, 150)

    Dim rowTop As Single: rowTop = boxTop + headerH
    Dim shpCircle As Shape, shpText As Shape
    Dim rcount As Long: rcount = 0

    For Each catKey In catDict.Keys
        rcount = rcount + 1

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
    cht.ChartTitle.Text = "RPA data"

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

    On Error Resume Next
    chartObj.Chart.FullSeriesCollection(1).LeaderLines.Format.Line.Visible = msoFalse
    On Error GoTo 0

    '---------------------------------------
    ' EXPORT
    '---------------------------------------
    chartObj.Chart.Export Filename:=outputPath, FilterName:="PNG"

    wb.Save

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Done"
End Sub


