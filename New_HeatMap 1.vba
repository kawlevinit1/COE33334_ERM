
Sub Macro1(sheetName As String, outputPath As String)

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
  '  filePath = "C:\Users\AjayParande\Documents\UiPath\vba\check.xlsx"
  '  sheetName = "Sheet1"
  '  outputPath = "C:\Users\Documents\UiPath\vba\chart.png"

   ' Set wb = Workbooks.Open(Filename:=filePath, ReadOnly:=False)

	Set wb = This.Workbook

    '---------------------------------------
    ' SOURCE SHEET
    '---------------------------------------
    Set src = wb.Worksheets(sheetName)

    '---------------------------------------
    ' NEW SHEET + CHART
    '---------------------------------------
    Set ws = wb.Worksheets.Add(After:=src)
    Set cht = ws.Shapes.AddChart2(240, xlXYScatter).Chart

    ' Resize and position chart
    Set chartObj = ws.ChartObjects(1)
    chartObj.Width = 500    ' Chart width
    chartObj.Height = 280   ' Chart height
    chartObj.Top = 10       ' Position from top
    chartObj.Left = 200     ' Position from left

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
    ' PLOT AREA DIMENSIONS
    '---------------------------------------
    Dim plotLeft As Double, plotTop As Double, plotWidth As Double, plotHeight As Double
    plotLeft = cht.PlotArea.InsideLeft
    plotTop = cht.PlotArea.InsideTop
    plotWidth = cht.PlotArea.InsideWidth
    plotHeight = cht.PlotArea.InsideHeight

    '---------------------------------------
    ' LEFT-ALIGN LABELS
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
    ' COLORING + LEGEND (AUTO CATEGORY COLORS)
    '===============================================================
    Dim rawVal As String, normKey As String
    Dim catDict As Object: Set catDict = CreateObject("Scripting.Dictionary")
    Dim displayDict As Object: Set displayDict = CreateObject("Scripting.Dictionary")

    Dim assignedColor As Long
    Dim nextColorIndex As Long: nextColorIndex = 1

    For i = 1 To ptCount
        rawVal = CStr(src.Range("A" & (i + 1)).Value)
        normKey = LCase(Trim(rawVal))
        If normKey = "" Then normKey = "(blank)"

        If Not catDict.Exists(normKey) Then
            assignedColor = RGB((nextColorIndex * 70) Mod 255, _
                                 (nextColorIndex * 110) Mod 255, _
                                 (nextColorIndex * 150) Mod 255)
            nextColorIndex = nextColorIndex + 1
            catDict.Add normKey, assignedColor
            displayDict.Add normKey, rawVal
        End If

        ser.Points(i).Format.Fill.ForeColor.RGB = catDict(normKey)
        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = catDict(normKey)
        ser.Points(i).DataLabel.Format.TextFrame2.TextRange.Font.Bold = msoTrue
    Next i

    '---------------------------------------
    ' LEGEND (REDUCED HEIGHT + MOVE LEFT)
    '---------------------------------------
    Dim legendBox As Shape
    Set legendBox = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, _
                        chartObj.Left - 170, chartObj.Top + 20, 150, 180) ' Adjusted position and height

        '---------------------------------------
    ' LEGEND TITLE USING HEADER OF COLUMN A
    '---------------------------------------
    legendBox.TextFrame2.TextRange.Text = src.Range("A1").Value & vbCrLf
    legendBox.TextFrame2.TextRange.Font.Size = 14
    legendBox.TextFrame2.TextRange.Font.Bold = msoTrue
    
    ' Add a blank line before items
    legendBox.TextFrame2.TextRange.InsertAfter vbCrLf



    legendBox.Line.Visible = msoTrue ' Add border
    legendBox.Line.ForeColor.RGB = RGB(150, 150, 150)

    Dim nm As Variant
    
Dim startPos As Long
For Each nm In catDict.Keys
    With legendBox.TextFrame2.TextRange
        startPos = .Length + 1
        .InsertAfter CStr(displayDict(nm)) & vbCrLf
        ' Apply color to the entire inserted text
        .Characters(startPos, Len(displayDict(nm))).Font.Fill.ForeColor.RGB = catDict(nm)
        .Characters(startPos, Len(displayDict(nm))).Font.Bold = msoTrue
    End With
Next nm


    legendBox.TextFrame2.TextRange.Font.Size = 12
    legendBox.TextFrame2.TextRange.Font.Bold = msoTrue

    '---------------------------------------
    ' CHART TITLE
    '---------------------------------------
    cht.HasTitle = True
    cht.ChartTitle.Text = "RPA data"

    '---------------------------------------
    ' HEATMAP BACKGROUND
    '---------------------------------------
    With cht.PlotArea.Format.Fill
        .Visible = msoTrue
        .TwoColorGradient Style:=msoGradientDiagonalDown, Variant:=2
        .ForeColor.RGB = RGB(0, 255, 0)
        .BackColor.RGB = RGB(255, 0, 0)
    End With

    cht.FullSeriesCollection(1).HasLeaderLines = False

    '---------------------------------------
    ' EXPORT FINAL CHART
    '---------------------------------------
    chartObj.Chart.Export Filename:=outputPath, FilterName:="PNG"

'---------------------------------------
' EXPORT LEGEND AS PNG (Universal Working Method)
'---------------------------------------
Dim legendPath As String
legendPath = Replace(outputPath, ".png", "_legend.png")

Dim shpRange As Object   'shapeRange OR picture
Dim legendImg As Shape
Dim tempChart As ChartObject

' Copy legend as picture
legendBox.CopyPicture Appearance:=xlScreen, Format:=xlPicture

' Activate sheet to paste
ws.Activate
ActiveSheet.Paste

' Get whatever was pasted (ShapeRange or Picture)
Set shpRange = Selection

' If it's a ShapeRange, get first element
If TypeName(shpRange) = "ShapeRange" Then
    Set legendImg = shpRange.Item(1)
Else
    ' It's a Picture object (legacy)
    Set legendImg = shpRange.ShapeRange.Item(1)
End If

' Create temporary chart the same size as the image
Set tempChart = ws.ChartObjects.Add(Left:=legendImg.Left, Top:=legendImg.Top, _
                                    Width:=legendImg.Width, Height:=legendImg.Height)

' Paste legend inside the chart
legendImg.Copy
tempChart.Activate
tempChart.Chart.Paste

' Export the final legend PNG
tempChart.Chart.Export legendPath, "PNG"

' Cleanup
tempChart.Delete
legendImg.Delete



    wb.Save

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

End Sub







