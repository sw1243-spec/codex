Attribute VB_Name = "ReworkSummaryDashboard"
Option Explicit

' Shared selected paths / settings (soft coding, selected once per run)
Private gTemplatePath As String
Private gMonthlyPath As String
Private gSummaryPath As String

' =============================================================================
' ONE-CLICK RUNNER
' Required execution order:
' 1) Build_Table_From_Template
' 2) Create_Pivot_From_Table
' 3) Build_Affectation_Table_Below_Pivot
' 4) Create_Rework_Charts_From_Table
' 5) Create_Pivot_From_Affectation_Table
' 6) Make_Chart1_Perfect_Match
' 7) Make_Chart2_Perfect_Match
' 8) Force_Charts_LegendBottom_WhiteFill
' 9) Run_Rework_With_FullPath
' =============================================================================
Public Sub Run_All_OneClick()

    Run_All_OneClick_Injected "", "", ""

End Sub

Public Sub Run_All_OneClick_Injected(Optional ByVal templatePath As String = "", _
                                     Optional ByVal monthlyPath As String = "", _
                                     Optional ByVal summaryPath As String = "")

    On Error GoTo EH

    ApplyInjectedPaths templatePath, monthlyPath, summaryPath

    If Not EnsureSelectedPaths(True, True, True) Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 1) Build the main table in Monthly.xlsx (Line / Reworked / Production)
    Build_Table_From_Template

    ' 2) Create ERP pivot (ERP_Pivot) on Pivot_Report from the main table
    Create_Pivot_From_Table

    ' 3) Build Affectation summary table below ERP_Pivot
    Build_Affectation_Table_Below_Pivot

    ' 4) Create rework charts from the main table on Pivot_Report
    Create_Rework_Charts_From_Table

    ' 5) Create pivot from Affectation table (Affectation_Pivot)
    Create_Pivot_From_Affectation_Table

    ' 6) Create Chart 1 perfect match (Production vs Rework)
    Make_Chart1_Perfect_Match

    ' 7) Create Chart 2 perfect match (Rework vs Rework %)
    Make_Chart2_Perfect_Match

    ' 8) Force chart formatting: legend bottom + white fill
    Force_Charts_LegendBottom_WhiteFill

    ' 9) Update summary workbook from Monthly and refresh summary charts
    Run_Rework_With_FullPath

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "All steps completed."
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description

End Sub


' =============================================================================
' Build the main output table in Monthly.xlsx using template.xlsx pivot grand totals
' Output columns (Monthly.xlsx sheet1):
'   A: Line
'   B: Reworked
'   C: Production (filled by ERP mapping)
' Steps:
' - Clears A:C
' - Writes headers
' - Loops each sheet in template.xlsx:
'   - Refreshes the first pivot cache (if any)
'   - Gets grand total value
'   - Writes (sheet name, grand total) into output table
' - Sorts by Line
' - Fills Production by ERP mapping (VLOOKUP from J2:K10)
' - Adds Total row with SUM formulas
' =============================================================================
Public Sub Build_Table_From_Template()

    Dim wbTemplate As Workbook
    Dim wbMonthly As Workbook

    Dim wsOut As Worksheet
    Dim ws As Worksheet

    Dim nextRow As Long
    Dim lastDataRow As Long
    Dim gt As Variant

    Application.ScreenUpdating = False

    If Not EnsureSelectedPaths(True, True, False) Then Exit Sub

    Set wbTemplate = EnsureWorkbookOpen(gTemplatePath)
    Set wbMonthly = EnsureWorkbookOpen(gMonthlyPath)

    Set wsOut = wbMonthly.Worksheets(1)

    wsOut.Range("A:C").ClearContents

    wsOut.Range("A1").Value = "Line"
    wsOut.Range("B1").Value = "Reworked"
    wsOut.Range("C1").Value = "Production"

    nextRow = 2

    For Each ws In wbTemplate.Worksheets

        If ws.PivotTables.Count > 0 Then

            ws.PivotTables(1).PivotCache.Refresh

            gt = GetGrandTotal(ws.PivotTables(1))

            wsOut.Cells(nextRow, 1).Value = ws.Name
            wsOut.Cells(nextRow, 2).Value = SafeToNumber(gt)

            nextRow = nextRow + 1

        End If

    Next ws

    lastDataRow = nextRow - 1

    If lastDataRow >= 2 Then

        wsOut.Range("A2:C" & lastDataRow).Sort _
            Key1:=wsOut.Range("A2"), _
            Order1:=xlAscending, _
            Header:=xlNo

        ' Add ERP production matching
        Call Fill_Production_From_ERP(wsOut, lastDataRow)

        wsOut.Cells(nextRow, 1).Value = "Total"
        wsOut.Cells(nextRow, 2).Formula = "=SUM(B2:B" & lastDataRow & ")"
        wsOut.Cells(nextRow, 3).Formula = "=SUM(C2:C" & lastDataRow & ")"

    End If

    wbMonthly.Save

    MsgBox "Completed"

End Sub


' =============================================================================
' Fill Production values from an ERP mapping table via VLOOKUP
' - Reads key from column A (Line)
' - Normalizes key by removing "Pivot_Line_" and "Line_"
' - Converts numeric keys to Long, otherwise lower+trim text
' - Looks up in J2:K10 (K is return column)
' - Writes match into column C
' =============================================================================
Private Sub Fill_Production_From_ERP(ws As Worksheet, lastRow As Long)

    Dim i As Long
    Dim keyValue As Variant
    Dim erpValue As Variant

    For i = 2 To lastRow

        keyValue = ws.Cells(i, "A").Value

        keyValue = Replace(keyValue, "Pivot_Line_", "")
        keyValue = Replace(keyValue, "Line_", "")

        If IsNumeric(keyValue) Then
            keyValue = CLng(keyValue)
        Else
            keyValue = LCase(Trim(keyValue))
        End If

        erpValue = Application.VLookup(keyValue, ws.Range("J2:K10"), 2, False)

        If Not IsError(erpValue) Then
            ws.Cells(i, "C").Value = erpValue
        End If

    Next i

End Sub


' =============================================================================
' Get pivot grand total from the first data field
' =============================================================================
Private Function GetGrandTotal(pt As PivotTable) As Variant

    On Error Resume Next
    GetGrandTotal = pt.GetPivotData(pt.DataFields(1).Name).Value

End Function


' =============================================================================
' Safe conversion to number
' =============================================================================
Private Function SafeToNumber(v As Variant) As Double
    If IsNumeric(v) Then
        SafeToNumber = CDbl(v)
    Else
        SafeToNumber = 0
    End If
End Function


' =============================================================================
' Create ERP pivot on Pivot_Report from the main table (sheet1 A:C)
' - Opens Monthly.xlsx
' - Deletes Pivot_Report sheet if it exists
' - Creates a new Pivot_Report sheet
' - Creates pivot named "ERP_Pivot" at A3
' - Adds fields:
'   Rows: Line
'   Values: Sum of Reworked, Sum of Production
' =============================================================================
Public Sub Create_Pivot_From_Table()

    Dim wb As Workbook
    Dim wsData As Worksheet
    Dim wsPivot As Worksheet
    Dim lastRow As Long
    Dim pCache As PivotCache
    Dim pTable As PivotTable

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set wsData = wb.Worksheets(1)

    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    On Error Resume Next
    Application.DisplayAlerts = False
    wb.Worksheets("Pivot_Report").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsPivot = wb.Worksheets.Add
    wsPivot.Name = "Pivot_Report"

    Set pCache = wb.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=wsData.Range("A1:C" & lastRow))

    Set pTable = pCache.CreatePivotTable( _
        TableDestination:=wsPivot.Range("A3"), _
        TableName:="ERP_Pivot")

    With pTable
        .PivotFields("Line").Orientation = xlRowField
        .PivotFields("Line").Position = 1

        .AddDataField .PivotFields("Reworked"), "Sum of Reworked", xlSum
        .AddDataField .PivotFields("Production"), "Sum of Production", xlSum
    End With

    wb.Save

    MsgBox "Pivot table created."

End Sub


' =============================================================================
' Main: Create 2 rework charts on Pivot_Report using the main table data
' - Does NOT touch the existing pivot table
' - Uses table on Monthly sheet (Line / Reworked / Production)
' - Splits categories into A,B,C and 1 to 6
' - Cleans labels by removing "Pivot_" and "_" (shows "Line A", "Line 1")
' - Highlights max bar in each chart
' =============================================================================
Public Sub Create_Rework_Charts_From_Table()

    Dim wb As Workbook
    Dim wsData As Worksheet
    Dim wsChart As Worksheet

    Dim rngABC As Range
    Dim rng123 As Range

    Dim lastRow As Long
    Dim totalRow As Long

    Dim ch1 As ChartObject
    Dim ch2 As ChartObject

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set wsData = wb.Worksheets(1)
    Set wsChart = wb.Worksheets("Pivot_Report")

    lastRow = wsData.Cells(wsData.Rows.Count, "A").End(xlUp).Row

    totalRow = FindRowByExactText(wsData, "A", "Total")
    If totalRow > 0 Then lastRow = totalRow - 1

    Set rngABC = BuildCategoryRange(wsData, 2, lastRow, True)
    Set rng123 = BuildCategoryRange(wsData, 2, lastRow, False)

    DeleteAllCharts wsChart

    Set ch1 = wsChart.ChartObjects.Add(40, 40, 500, 300)
    SetupColumnChart_FromRanges ch1.Chart, rngABC, "Rework by Line", RGB(190, 180, 255)

    Set ch2 = wsChart.ChartObjects.Add(580, 40, 500, 300)
    SetupColumnChart_FromRanges ch2.Chart, rng123, "Rework by Line", RGB(60, 100, 200)

    MsgBox "Charts created."

End Sub


' =============================================================================
' Build range for chart source (2 columns: Category + Value)
' - isABC = True  -> Pivot_Line_A/B/C
' - isABC = False -> Pivot_Line_1 to Pivot_Line_6
' Returns a 2-column range (Category in Col A, Value in Col B)
' =============================================================================
Private Function BuildCategoryRange(ws As Worksheet, firstRow As Long, lastRow As Long, isABC As Boolean) As Range

    Dim tmp As Worksheet
    Dim r As Long
    Dim outRow As Long
    Dim key As String
    Dim cleaned As String
    Dim tmpName As String

    tmpName = IIf(isABC, "__tmp_chart_data_ABC__", "__tmp_chart_data_123__")
    Set tmp = GetOrCreateTempSheet(ws.Parent, tmpName)
    tmp.Cells.Clear

    tmp.Range("A1").Value = "Line"
    tmp.Range("B1").Value = "Reworked"
    outRow = 2

    For r = firstRow To lastRow
        key = Trim$(CStr(ws.Cells(r, "A").Value))

        If isABC Then
            If Right$(key, 2) = "_A" Or Right$(key, 2) = "_B" Or Right$(key, 2) = "_C" Then
                cleaned = CleanLabelText(key)
                tmp.Cells(outRow, "A").Value = cleaned
                tmp.Cells(outRow, "B").Value = ws.Cells(r, "B").Value
                outRow = outRow + 1
            End If
        Else
            If Right$(key, 2) = "_1" Or Right$(key, 2) = "_2" Or Right$(key, 2) = "_3" _
               Or Right$(key, 2) = "_4" Or Right$(key, 2) = "_5" Or Right$(key, 2) = "_6" Then
                cleaned = CleanLabelText(key)
                tmp.Cells(outRow, "A").Value = cleaned
                tmp.Cells(outRow, "B").Value = ws.Cells(r, "B").Value
                outRow = outRow + 1
            End If
        End If
    Next r

    Set BuildCategoryRange = tmp.Range("A1:B" & (outRow - 1))

End Function


' =============================================================================
' Configure a column chart from a 2-column range (Category + Value)
' - Highlights the max bar with highlightColor, all others gray
' - Adds data labels above bars
' - Fixes Y-axis max at 700
' =============================================================================
Private Sub SetupColumnChart_FromRanges(ch As Chart, src As Range, chartTitle As String, highlightColor As Long)

    Dim s As Series
    Dim i As Long
    Dim maxVal As Double
    Dim maxIndex As Long
    Dim j As Long

    ch.SetSourceData Source:=src
    ch.ChartType = xlColumnClustered
    ch.HasTitle = True
    ch.chartTitle.Text = chartTitle

    With ch.Axes(xlValue)
        .MinimumScaleIsAuto = True
        .MaximumScaleIsAuto = False
        .MaximumScale = 700
    End With

    Set s = ch.SeriesCollection(1)
    s.HasDataLabels = True

    On Error Resume Next
    For j = 1 To s.Points.Count
        s.Points(j).HasDataLabel = True
        s.Points(j).DataLabel.Position = xlLabelPositionOutsideEnd
        s.Points(j).DataLabel.Font.Size = 10
        s.Points(j).DataLabel.Font.Bold = False
    Next j
    On Error GoTo 0

    maxVal = -1
    maxIndex = 1
    For i = 1 To s.Points.Count
        If CDbl(s.Values(i)) > maxVal Then
            maxVal = CDbl(s.Values(i))
            maxIndex = i
        End If
    Next i

    For i = 1 To s.Points.Count
        s.Points(i).Format.Fill.ForeColor.RGB = RGB(170, 170, 170)
        With s.Points(i).DataLabel
            .Font.Size = 10
            .Font.Bold = False
        End With
    Next i

    s.Points(maxIndex).Format.Fill.ForeColor.RGB = highlightColor

End Sub


' =============================================================================
' Delete all charts on a worksheet
' =============================================================================
Private Sub DeleteAllCharts(ws As Worksheet)
    Dim co As ChartObject
    For Each co In ws.ChartObjects
        co.Delete
    Next co
End Sub


' =============================================================================
' Clean label: remove "Pivot_" and replace "_" with space
' =============================================================================
Private Function CleanLabelText(ByVal txt As String) As String
    txt = Replace(txt, "Pivot_", "")
    txt = Replace(txt, "_", " ")
    CleanLabelText = txt
End Function


' =============================================================================
' Find a row by exact match in a specific column
' Returns 0 if not found
' =============================================================================
Private Function FindRowByExactText(ws As Worksheet, colLetter As String, findText As String) As Long
    Dim r As Range
    Set r = ws.Columns(colLetter).Find(What:=findText, LookIn:=xlValues, LookAt:=xlWhole)
    If r Is Nothing Then
        FindRowByExactText = 0
    Else
        FindRowByExactText = r.Row
    End If
End Function


' =============================================================================
' Get or create a hidden temp sheet
' - Creates a very hidden sheet if it does not exist
' =============================================================================
Private Function GetOrCreateTempSheet(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateTempSheet = wb.Worksheets(sheetName)
    On Error GoTo 0

    If GetOrCreateTempSheet Is Nothing Then
        Set GetOrCreateTempSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        GetOrCreateTempSheet.Name = sheetName
        GetOrCreateTempSheet.Visible = xlSheetVeryHidden
    End If
End Function


' =============================================================================
' Build formatted summary table below ERP_Pivot
' Layout:
'   Line | Total Production | Rework | Affectation
' - Pulls values from ERP_Pivot using GetPivotData
' - Formats Production with thousands separator, Rework as integer, Affectation as percent
' =============================================================================
Public Sub Build_Affectation_Table_Below_Pivot()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim pt As PivotTable

    Dim startRow As Long
    Dim outRow As Long
    Dim pi As PivotItem

    Dim prodVal As Double
    Dim reworkVal As Double

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set ws = wb.Worksheets("Pivot_Report")
    If ws.PivotTables.Count = 0 Then
        MsgBox "No PivotTable found."
        Exit Sub
    End If

    Set pt = ws.PivotTables(1)

    startRow = pt.TableRange2.Row + pt.TableRange2.Rows.Count + 16

    ws.Cells(startRow, 1).Value = "Line"
    ws.Cells(startRow, 2).Value = "Total Production"
    ws.Cells(startRow, 3).Value = "Rework"
    ws.Cells(startRow, 4).Value = "Affectation"

    outRow = startRow + 1

    For Each pi In pt.PivotFields("Line").PivotItems

        If pi.Name <> "Total" And pi.Name <> "Grand Total" Then

            ws.Cells(outRow, 1).Value = Replace(Replace(pi.Name, "Pivot_", ""), "_", " ")

            prodVal = pt.GetPivotData("Sum of Production", "Line", pi.Name)
            reworkVal = pt.GetPivotData("Sum of Reworked", "Line", pi.Name)

            ws.Cells(outRow, 2).Value = prodVal
            ws.Cells(outRow, 3).Value = reworkVal

            If prodVal <> 0 Then
                ws.Cells(outRow, 4).Value = reworkVal / prodVal
            Else
                ws.Cells(outRow, 4).Value = 0
            End If

            outRow = outRow + 1

        End If

    Next pi

    ws.Range(ws.Cells(startRow + 1, 2), ws.Cells(outRow - 1, 2)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(startRow + 1, 3), ws.Cells(outRow - 1, 3)).NumberFormat = "0"
    ws.Range(ws.Cells(startRow + 1, 4), ws.Cells(outRow - 1, 4)).NumberFormat = "0.00%"

    ws.Columns("A:D").AutoFit

    MsgBox "Affectation summary table created."

End Sub


' =============================================================================
' Create pivot from Affectation summary table
' - Sort order: Line A,B,C then Line 1 to Line 6
' - Disables row and column grand totals
' =============================================================================
Public Sub Create_Pivot_From_Affectation_Table()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim headerRow As Long
    Dim lastRow As Long
    Dim srcRange As Range
    Dim pCache As PivotCache
    Dim pTable As PivotTable
    Dim startCell As Range

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set ws = wb.Worksheets("Pivot_Report")

    headerRow = FindAffectationTableHeaderRow(ws)
    If headerRow = 0 Then
        MsgBox "Affectation table header row not found.", vbCritical
        Exit Sub
    End If

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow <= headerRow Then
        MsgBox "Affectation table has no data rows.", vbCritical
        Exit Sub
    End If

    Set srcRange = ws.Range(ws.Cells(headerRow, 1), ws.Cells(lastRow, 4))

    On Error Resume Next
    ws.PivotTables("Affectation_Pivot").TableRange2.Clear
    On Error GoTo 0

    Set pCache = wb.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=srcRange)

    Set startCell = ws.Cells(lastRow + 3, 1)

    Set pTable = pCache.CreatePivotTable( _
        TableDestination:=startCell, _
        TableName:="Affectation_Pivot")

    With pTable

        .PivotFields("Line").Orientation = xlRowField
        .PivotFields("Line").Position = 1

        .AddDataField .PivotFields("Total Production"), _
            "Sum of Total Production", xlSum

        .AddDataField .PivotFields("Rework"), _
            "Sum of Rework", xlSum

        .AddDataField .PivotFields("Affectation"), _
            "Average Affectation", xlAverage

        .RowGrand = False
        .ColumnGrand = False

    End With

    Application.AddCustomList ListArray:=Array( _
        "Line A", "Line B", "Line C", _
        "Line 1", "Line 2", "Line 3", "Line 4", "Line 5", "Line 6")

    With pTable.PivotFields("Line")
        .AutoSort xlAscending, .Name
    End With

    MsgBox "Affectation Pivot Created."

End Sub

Private Function FindAffectationTableHeaderRow(ByVal ws As Worksheet) As Long

    Dim r As Long
    Dim h1 As String
    Dim h2 As String
    Dim h3 As String
    Dim h4 As String

    For r = 1 To 300
        h1 = LCase$(Trim$(CStr(ws.Cells(r, 1).Value)))
        h2 = LCase$(Trim$(CStr(ws.Cells(r, 2).Value)))
        h3 = LCase$(Trim$(CStr(ws.Cells(r, 3).Value)))
        h4 = LCase$(Trim$(CStr(ws.Cells(r, 4).Value)))

        If h1 = "line" And h2 = "total production" And h3 = "rework" And h4 = "affectation" Then
            FindAffectationTableHeaderRow = r
            Exit Function
        End If
    Next r

End Function


' =============================================================================
' Chart 1 perfect match:
' - Production as clustered columns (primary axis)
' - Rework as line with markers (secondary axis)
' - Secondary axis max fixed to 1000
' - Legend bottom
' - Uses a hidden temp table in a very hidden sheet
' =============================================================================
Public Sub Make_Chart1_Perfect_Match()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim pt As PivotTable

    Dim tmp As Worksheet
    Dim r As Long, i As Long
    Dim orderArr As Variant, key As String

    Dim prod As Double, rwk As Double

    Dim chObj As ChartObject
    Dim ch As Chart
    Dim sProd As Series, sRew As Series

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set ws = wb.Worksheets("Pivot_Report")
    Set pt = ws.PivotTables("ERP_Pivot")

    Set tmp = GetOrCreateTempSheet_Perfect(wb, "__tmp_chart1_perfect__")
    tmp.Cells.Clear

    tmp.Range("A1").Value = "Line"
    tmp.Range("B1").Value = "Total Production"
    tmp.Range("C1").Value = "Rework"

    orderArr = Array("Pivot_Line_A", "Pivot_Line_B", "Pivot_Line_C", _
                     "Pivot_Line_1", "Pivot_Line_2", "Pivot_Line_3", _
                     "Pivot_Line_4", "Pivot_Line_5", "Pivot_Line_6")

    r = 2
    For i = LBound(orderArr) To UBound(orderArr)
        key = CStr(orderArr(i))

        prod = GetPivotNumber_Perfect(pt, "Sum of Production", key)
        rwk = GetPivotNumber_Perfect(pt, "Sum of Reworked", key)
        If rwk = 0 Then rwk = GetPivotNumber_Perfect(pt, "Sum of Rework", key)

        tmp.Cells(r, 1).Value = CleanLabel_Perfect(key)
        tmp.Cells(r, 2).Value = prod
        tmp.Cells(r, 3).Value = rwk
        r = r + 1
    Next i

    DeleteChartByName_Perfect ws, "ch_Prod_Rework_Perfect"

    Set chObj = ws.ChartObjects.Add(40, 40, 900, 360)
    chObj.Name = "ch_Prod_Rework_Perfect"
    Set ch = chObj.Chart

    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop

    ch.ChartType = xlColumnClustered
    ch.HasTitle = True
    ch.chartTitle.Text = "Production vs Rework by Line"
    ch.chartTitle.Font.Bold = True

    Set sProd = ch.SeriesCollection.NewSeries
    With sProd
        .Name = "Total Production"
        .XValues = tmp.Range("A2:A" & (r - 1))
        .Values = tmp.Range("B2:B" & (r - 1))
        .ChartType = xlColumnClustered
        .AxisGroup = xlPrimary

        .Format.Fill.Visible = msoTrue
        .Format.Fill.ForeColor.RGB = RGB(68, 114, 196)
        .Format.Line.Visible = msoFalse

        .HasDataLabels = True
        .DataLabels.Position = xlLabelPositionOutsideEnd
        .DataLabels.NumberFormat = "#,##0"
        .DataLabels.Font.Size = 10
    End With

    Set sRew = ch.SeriesCollection.NewSeries
    With sRew
        .Name = "Rework"
        .XValues = tmp.Range("A2:A" & (r - 1))
        .Values = tmp.Range("C2:C" & (r - 1))
        .ChartType = xlLineMarkers
        .AxisGroup = xlSecondary

        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(237, 125, 49)
        .Format.Line.Weight = 2#

        .MarkerStyle = xlMarkerStyleCircle
        .MarkerSize = 7
        .MarkerForegroundColor = RGB(237, 125, 49)
        .MarkerBackgroundColor = RGB(237, 125, 49)

        .HasDataLabels = True
        .DataLabels.Position = xlLabelPositionAbove
        .DataLabels.NumberFormat = "0"
        .DataLabels.Font.Size = 10
    End With

    On Error Resume Next

    With ch.Axes(xlValue, xlSecondary)
        .MinimumScale = 0
        .MaximumScale = 1000
        .MajorUnit = 100
        .HasTitle = True
        .AxisTitle.Text = "Rework Quantity"
    End With

    With ch.Axes(xlValue, xlPrimary)
        .MinimumScaleIsAuto = True
        .MaximumScaleIsAuto = True
        .HasTitle = True
        .AxisTitle.Text = "Production Quantity"
    End With

    On Error GoTo 0

    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
    ch.Legend.IncludeInLayout = False

    ch.ChartArea.Format.Fill.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse

    On Error Resume Next
    ch.Axes(xlCategory).TickLabelPosition = xlTickLabelPositionNextToAxis
    On Error GoTo 0

    MsgBox "Chart 1 perfect match completed."

End Sub


' =============================================================================
' Helpers for Chart 1 perfect match
' =============================================================================
Private Function GetPivotNumber_Perfect(pt As PivotTable, dataFieldCaption As String, lineKey As String) As Double
    On Error Resume Next
    GetPivotNumber_Perfect = CDbl(pt.GetPivotData(dataFieldCaption, "Line", lineKey).Value)
    If Err.Number <> 0 Then
        Err.Clear
        GetPivotNumber_Perfect = 0
    End If
    On Error GoTo 0
End Function

Private Function CleanLabel_Perfect(ByVal txt As String) As String
    txt = Replace(txt, "Pivot_", "")
    txt = Replace(txt, "_", " ")
    CleanLabel_Perfect = txt
End Function

Private Sub DeleteChartByName_Perfect(ws As Worksheet, chartName As String)
    Dim co As ChartObject
    On Error Resume Next
    Set co = ws.ChartObjects(chartName)
    If Not co Is Nothing Then co.Delete
    On Error GoTo 0
End Sub

Private Function GetOrCreateTempSheet_Perfect(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateTempSheet_Perfect = wb.Worksheets(sheetName)
    On Error GoTo 0

    If GetOrCreateTempSheet_Perfect Is Nothing Then
        Set GetOrCreateTempSheet_Perfect = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        GetOrCreateTempSheet_Perfect.Name = sheetName
        GetOrCreateTempSheet_Perfect.Visible = xlSheetVeryHidden
    End If
End Function


' =============================================================================
' Chart 2 perfect match:
' - Rework as clustered columns (primary axis)
' - Rework % as line with markers (secondary axis, 0% to 10%)
' - Legend bottom
' - Uses a hidden temp table in a very hidden sheet
' =============================================================================
Public Sub Make_Chart2_Perfect_Match()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim pt As PivotTable

    Dim tmp As Worksheet
    Dim r As Long, i As Long
    Dim orderArr As Variant, key As String

    Dim rwk As Double, aff As Double

    Dim chObj As ChartObject
    Dim ch As Chart
    Dim sBar As Series, sLine As Series

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set ws = wb.Worksheets("Pivot_Report")
    Set pt = ws.PivotTables("Affectation_Pivot")

    Set tmp = GetOrCreateTempSheet_C2(wb, "__tmp_chart2_perfect__")
    tmp.Cells.Clear

    tmp.Range("A1").Value = "Line"
    tmp.Range("B1").Value = "Rework"
    tmp.Range("C1").Value = "Rework %"

    orderArr = Array("Line A", "Line B", "Line C", _
                     "Line 1", "Line 2", "Line 3", _
                     "Line 4", "Line 5", "Line 6")

    r = 2
    For i = LBound(orderArr) To UBound(orderArr)
        key = CStr(orderArr(i))

        rwk = GetPivotNumber_C2(pt, "Sum of Rework", key)
        If rwk = 0 Then rwk = GetPivotNumber_C2(pt, "Sum of Reworked", key)

        aff = GetPivotNumber_C2(pt, "Average Affectation", key)
        If aff = 0 Then aff = GetPivotNumber_C2(pt, "Average of Affectation", key)

        tmp.Cells(r, 1).Value = key
        tmp.Cells(r, 2).Value = rwk
        tmp.Cells(r, 3).Value = aff
        r = r + 1
    Next i

    DeleteChartByName_C2 ws, "ch_Rework_Affect_Perfect"

    Set chObj = ws.ChartObjects.Add(40, 430, 900, 360)
    chObj.Name = "ch_Rework_Affect_Perfect"
    Set ch = chObj.Chart

    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop

    ch.ChartType = xlColumnClustered
    ch.HasTitle = True
    ch.chartTitle.Text = "Rework by Line vs Production % Affectation by Line"
    ch.chartTitle.Font.Bold = True

    Set sBar = ch.SeriesCollection.NewSeries
    With sBar
        .Name = "Rework"
        .XValues = tmp.Range("A2:A" & (r - 1))
        .Values = tmp.Range("B2:B" & (r - 1))
        .ChartType = xlColumnClustered
        .AxisGroup = xlPrimary

        .Format.Fill.Visible = msoTrue
        .Format.Fill.ForeColor.RGB = RGB(0, 112, 192)
        .Format.Line.Visible = msoFalse

        .HasDataLabels = True
        .DataLabels.Position = xlLabelPositionOutsideEnd
        .DataLabels.NumberFormat = "0"
        .DataLabels.Font.Size = 10
    End With

    Set sLine = ch.SeriesCollection.NewSeries
    With sLine
        .Name = "Rework %"
        .XValues = tmp.Range("A2:A" & (r - 1))
        .Values = tmp.Range("C2:C" & (r - 1))
        .ChartType = xlLineMarkers
        .AxisGroup = xlSecondary

        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = RGB(237, 125, 49)
        .Format.Line.Weight = 2#

        .MarkerStyle = xlMarkerStyleCircle
        .MarkerSize = 7
        .MarkerForegroundColor = RGB(237, 125, 49)
        .MarkerBackgroundColor = RGB(237, 125, 49)

        .HasDataLabels = True
        .DataLabels.Position = xlLabelPositionAbove
        .DataLabels.NumberFormat = "0.00%"
        .DataLabels.Font.Size = 10
    End With

    On Error Resume Next

    With ch.Axes(xlValue, xlPrimary)
        .MinimumScale = 0
        .MaximumScaleIsAuto = True
        .HasTitle = True
        .AxisTitle.Text = "Rework Quantity"
    End With

    With ch.Axes(xlValue, xlSecondary)
        .MinimumScale = 0
        .MaximumScale = 0.1
        .MajorUnit = 0.01
        .TickLabels.NumberFormat = "0.00%"
        .HasTitle = True
        .AxisTitle.Text = "% of Rework vs Production"
    End With

    On Error GoTo 0

    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionBottom
    ch.Legend.IncludeInLayout = False

    ch.ChartArea.Format.Fill.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse

    MsgBox "Chart 2 perfect match completed."

End Sub


' =============================================================================
' Helpers for Chart 2 perfect match
' =============================================================================
Private Function GetPivotNumber_C2(pt As PivotTable, dataFieldCaption As String, lineKey As String) As Double
    On Error Resume Next
    GetPivotNumber_C2 = CDbl(pt.GetPivotData(dataFieldCaption, "Line", lineKey).Value)
    If Err.Number <> 0 Then
        Err.Clear
        GetPivotNumber_C2 = 0
    End If
    On Error GoTo 0
End Function

Private Sub DeleteChartByName_C2(ws As Worksheet, chartName As String)
    Dim co As ChartObject
    On Error Resume Next
    Set co = ws.ChartObjects(chartName)
    If Not co Is Nothing Then co.Delete
    On Error GoTo 0
End Sub

Private Function GetOrCreateTempSheet_C2(wb As Workbook, sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateTempSheet_C2 = wb.Worksheets(sheetName)
    On Error GoTo 0

    If GetOrCreateTempSheet_C2 Is Nothing Then
        Set GetOrCreateTempSheet_C2 = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        GetOrCreateTempSheet_C2.Name = sheetName
        GetOrCreateTempSheet_C2.Visible = xlSheetVeryHidden
    End If
End Function


' =============================================================================
' Force formatting for all charts on Pivot_Report:
' - Legend bottom
' - ChartArea fill = white
' - PlotArea fill = white
' =============================================================================
Public Sub Force_Charts_LegendBottom_WhiteFill()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim co As ChartObject
    Dim ch As Chart

    If Not EnsureSelectedPaths(False, True, False) Then Exit Sub

    Set wb = EnsureWorkbookOpen(gMonthlyPath)
    Set ws = wb.Worksheets("Pivot_Report")

    For Each co In ws.ChartObjects

        Set ch = co.Chart

        ch.HasLegend = True
        ch.Legend.Position = xlLegendPositionBottom
        ch.Legend.IncludeInLayout = False

        ch.ChartArea.Format.Fill.Visible = msoTrue
        ch.ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)

        ch.PlotArea.Format.Fill.Visible = msoTrue
        ch.PlotArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)

        ch.Legend.IncludeInLayout = True
    Next co

    MsgBox "All charts set to Legend Bottom + White Fill."

End Sub


' ==========================================================
' Main Procedure (Full Path logic converted to shared soft paths)
' - Opens source/destination workbooks
' - Adds a NEW month column (always appends to the right)
' - Writes grouped Rework values into the new month column
' - Auto-fills Target value for the new month based on the nearest January Target
' - Refreshes charts to include the new month column
' - Saves Summary workbook and closes Monthly workbook only
' ==========================================================
Public Sub Run_Rework_With_FullPath()

    Run_Rework_With_FullPath_Injected "", ""

End Sub

Public Sub Run_Rework_With_FullPath_Injected(Optional ByVal monthlyPath As String = "", _
                                             Optional ByVal summaryPath As String = "")

    Dim wbSrc As Workbook
    Dim wbDst As Workbook

    On Error GoTo EH

    ApplyInjectedPaths "", monthlyPath, summaryPath

    If Not EnsureSelectedPaths(False, True, True) Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbSrc = EnsureWorkbookOpen(gMonthlyPath)
    Set wbDst = EnsureWorkbookOpen(gSummaryPath)

    Call Pull_Rework_Grouped(wbSrc, wbDst, Format(Date, "mmmm"))
    Call Auto_Fill_Target_For_Year(wbDst)
    Call Refresh_Summary_Charts(wbDst)
    Call RenameSummaryArtifactsForCurrentMonth(wbDst)

    wbDst.Save
    wbSrc.Close SaveChanges:=True

CleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Process Completed Successfully."
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Error: " & Err.Description

End Sub


' ==========================================================
' Pull Rework values from source pivot table and write them to
' a NEW month column on the destination summary table.
' IMPORTANT: This always appends a new month column (never overwrites).
' ==========================================================
Public Sub Pull_Rework_Grouped(wbSrc As Workbook, wbDst As Workbook, monthName As String)

    Dim wsSrc As Worksheet
    Dim wsDst As Worksheet

    Set wsSrc = wbSrc.Worksheets("Pivot_Report")
    Set wsDst = ResolveSummarySheet_Soft(wbDst)
    If wsDst Is Nothing Then
        MsgBox "Summary sheet not found automatically.", vbCritical
        Exit Sub
    End If

    monthName = Application.WorksheetFunction.Proper(monthName)

    Dim headerCell As Range
    Dim reworkHeader As Range
    Dim colLine As Long, colRework As Long
    Dim headerRow As Long, lastRow As Long
    Dim r As Long

    Set headerCell = wsSrc.Cells.Find(What:="Line", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If headerCell Is Nothing Then
        MsgBox "'Line' header not found on Pivot_Report.", vbCritical
        Exit Sub
    End If

    headerRow = headerCell.Row
    colLine = headerCell.Column

    Set reworkHeader = wsSrc.Rows(headerRow).Find(What:="Rework", LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If reworkHeader Is Nothing Then
        MsgBox "'Rework' header not found on Pivot_Report.", vbCritical
        Exit Sub
    End If

    colRework = reworkHeader.Column
    lastRow = wsSrc.Cells(wsSrc.Rows.Count, colLine).End(xlUp).Row

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    dict("Line A") = 0#
    dict("Line B") = 0#
    dict("Line C") = 0#
    dict("Line 1&2") = 0#
    dict("Line 3&4") = 0#
    dict("Line 5&6") = 0#
    dict("Other") = 0#
    dict("Total") = 0#

    Dim lineText As String
    Dim val As Double

    For r = headerRow + 1 To lastRow

        lineText = Trim(CStr(wsSrc.Cells(r, colLine).Value))
        If lineText = "" Then Exit For

        If IsNumeric(wsSrc.Cells(r, colRework).Value) Then
            val = CDbl(wsSrc.Cells(r, colRework).Value)
        Else
            val = 0#
        End If

        dict("Total") = dict("Total") + val

        Select Case UCase$(lineText)
            Case "LINE A": dict("Line A") = dict("Line A") + val
            Case "LINE B": dict("Line B") = dict("Line B") + val
            Case "LINE C": dict("Line C") = dict("Line C") + val
            Case "LINE 1", "LINE 2": dict("Line 1&2") = dict("Line 1&2") + val
            Case "LINE 3", "LINE 4": dict("Line 3&4") = dict("Line 3&4") + val
            Case "LINE 5", "LINE 6": dict("Line 5&6") = dict("Line 5&6") + val
            Case Else: dict("Other") = dict("Other") + val
        End Select

    Next r

    Dim lastCol As Long
    Dim targetCol As Long

    lastCol = wsDst.Cells(11, wsDst.Columns.Count).End(xlToLeft).Column
    targetCol = lastCol + 1

    wsDst.Cells(11, targetCol).Value = monthName

    Dim key As Variant
    Dim labelCell As Range

    For Each key In dict.Keys

        Set labelCell = wsDst.Columns("C").Find(What:=key, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)

        If Not labelCell Is Nothing Then
            wsDst.Cells(labelCell.Row, targetCol).Value = dict(key)
        End If

    Next key

End Sub


' ==========================================================
' Auto Fill Target for the Same Year
' - The new month column is always the last month column
' - If the new month is January: do nothing (keep manual input)
' - Otherwise: copy Target value from the nearest January to the left
' ==========================================================
Public Sub Auto_Fill_Target_For_Year(wb As Workbook)

    Dim ws As Worksheet
    Set ws = ResolveSummarySheet_Soft(wb)
    If ws Is Nothing Then
        MsgBox "Summary sheet not found automatically.", vbCritical
        Exit Sub
    End If

    Dim headerRow As Long
    Dim firstCol As Long
    Dim lastCol As Long

    FindMonthHeaderRow ws, headerRow, firstCol, lastCol
    If headerRow = 0 Then
        MsgBox "Month header row not found (could not locate January~December).", vbCritical
        Exit Sub
    End If

    Dim targetRow As Long
    Dim r As Long

    For r = headerRow + 1 To ws.Rows.Count
        If LCase$(Trim$(CStr(ws.Cells(r, 3).Value))) = "target" Then
            targetRow = r
            Exit For
        End If

        If r > headerRow + 200 Then Exit For
    Next r

    If targetRow = 0 Then
        MsgBox "'Target' label not found in Column C.", vbCritical
        Exit Sub
    End If

    Dim currentCol As Long
    currentCol = lastCol

    If LCase$(Trim$(CStr(ws.Cells(headerRow, currentCol).Value))) = "january" Then Exit Sub

    Dim januaryCol As Long

    For januaryCol = currentCol To firstCol Step -1
        If LCase$(Trim$(CStr(ws.Cells(headerRow, januaryCol).Value))) = "january" Then Exit For
    Next januaryCol

    If januaryCol < firstCol Then
        MsgBox "No January column found to the left to copy Target from.", vbCritical
        Exit Sub
    End If

    ws.Cells(targetRow, currentCol).Value = ws.Cells(targetRow, januaryCol).Value

End Sub


' ------------------------------------------------------------
' Find the month header row (a row containing January~December),
' then return:
' - headerRow: row index where month headers exist
' - firstCol : first column in that row that is a month name
' - lastCol  : last column in that row that is a month name
' NOTE: Supports repeating months across years
' ------------------------------------------------------------
Private Sub FindMonthHeaderRow(ByVal ws As Worksheet, _
                               ByRef headerRow As Long, _
                               ByRef firstCol As Long, _
                               ByRef lastCol As Long)

    Dim months As Variant
    months = Array("January", "February", "March", "April", "May", "June", _
                   "July", "August", "September", "October", "November", "December")

    Dim m As Variant
    Dim foundCell As Range
    Dim lookRange As Range
    Dim c As Long

    headerRow = 0
    firstCol = 0
    lastCol = 0

    Set lookRange = ws.Range("A1:AZ200")

    For Each m In months
        Set foundCell = lookRange.Find(What:=m, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
        If Not foundCell Is Nothing Then
            headerRow = foundCell.Row
            Exit For
        End If
    Next m

    If headerRow = 0 Then Exit Sub

    For c = 1 To ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
        If IsMonthName(ws.Cells(headerRow, c).Value) Then
            If firstCol = 0 Then firstCol = c
            lastCol = c
        End If
    Next c

End Sub


' ------------------------------------------------------------
' Returns True if the cell value is a month name (January~December)
' ------------------------------------------------------------
Private Function IsMonthName(ByVal v As Variant) As Boolean

    Dim s As String
    s = LCase$(Trim$(CStr(v)))

    Select Case s
        Case "january", "february", "march", "april", "may", "june", _
             "july", "august", "september", "october", "november", "december"
            IsMonthName = True
        Case Else
            IsMonthName = False
    End Select

End Function


' ==========================================================
' Refresh all charts on the Summary sheet (safer version).
' Uses the workbook passed in, so file name changes do not matter.
' ==========================================================
Public Sub Refresh_Summary_Charts(wb As Workbook)

    Dim ws As Worksheet
    Dim headerRow As Long
    Dim firstCol As Long
    Dim lastCol As Long
    Dim lastValueRow As Long
    Dim tableRange As Range

    Set ws = ResolveSummarySheet_Soft(wb)
    If ws Is Nothing Then Exit Sub

    FindMonthHeaderRow ws, headerRow, firstCol, lastCol
    If headerRow = 0 Then Exit Sub

    lastValueRow = ws.Cells(ws.Rows.Count, lastCol).End(xlUp).Row

    Set tableRange = ws.Range(ws.Cells(headerRow, firstCol), _
                              ws.Cells(lastValueRow, lastCol))

    RefreshAllChartsOnSheet ws, tableRange

End Sub


' ==========================================================
' Reconnect all charts on the sheet to a new source range.
' ==========================================================
Private Sub RefreshAllChartsOnSheet(ByVal ws As Worksheet, ByVal srcRange As Range)

    Dim co As ChartObject

    For Each co In ws.ChartObjects
        co.Chart.SetSourceData Source:=srcRange
    Next co

End Sub


' =============================================================================
' Soft-coding helpers
' =============================================================================
Private Function EnsureSelectedPaths(ByVal needTemplate As Boolean, _
                                     ByVal needMonthly As Boolean, _
                                     ByVal needSummary As Boolean) As Boolean
    If needTemplate Then
        If Len(gTemplatePath) = 0 Then
            gTemplatePath = PickWorkbookPath_Soft("Select TEMPLATE workbook")
            If Len(gTemplatePath) = 0 Then Exit Function
        End If
    End If

    If needMonthly Then
        If Len(gMonthlyPath) = 0 Then
            gMonthlyPath = PickWorkbookPath_Soft("Select MONTHLY workbook")
            If Len(gMonthlyPath) = 0 Then Exit Function
        End If
    End If

    If needSummary Then
        If Len(gSummaryPath) = 0 Then
            gSummaryPath = PickWorkbookPath_Soft("Select SUMMARY workbook")
            If Len(gSummaryPath) = 0 Then Exit Function
        End If
    End If

    EnsureSelectedPaths = True
End Function

Private Function PickWorkbookPath_Soft(ByVal dialogTitle As String) As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = dialogTitle
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xlsx;*.xlsm;*.xls"
        If .Show <> -1 Then Exit Function
        PickWorkbookPath_Soft = .SelectedItems(1)
    End With
End Function

Private Function EnsureWorkbookOpen(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    Dim target As String

    target = NormalizePath(fullPath)

    For Each wb In Application.Workbooks
        If StrComp(NormalizePath(wb.FullName), target, vbTextCompare) = 0 Then
            Set EnsureWorkbookOpen = wb
            Exit Function
        End If
    Next wb

    Set EnsureWorkbookOpen = Workbooks.Open(fullPath)
End Function

Private Function NormalizePath(ByVal p As String) As String
    NormalizePath = Replace(p, "/", "\")
End Function

Private Sub ApplyInjectedPaths(Optional ByVal templatePath As String = "", _
                               Optional ByVal monthlyPath As String = "", _
                               Optional ByVal summaryPath As String = "")

    If Len(templatePath) > 0 Then gTemplatePath = templatePath
    If Len(monthlyPath) > 0 Then gMonthlyPath = monthlyPath
    If Len(summaryPath) > 0 Then gSummaryPath = summaryPath

End Sub

Private Function ResolveSummarySheet_Soft(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If LCase$(Left$(Trim$(ws.Name), 7)) = "summary" Then
            Set ResolveSummarySheet_Soft = ws
            Exit Function
        End If
    Next ws

    If wb.Worksheets.Count = 1 Then
        Set ResolveSummarySheet_Soft = wb.Worksheets(1)
    End If

End Function

Private Sub RenameSummaryArtifactsForCurrentMonth(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim targetSheetName As String
    Dim targetWorkbookPath As String

    Set ws = ResolveSummarySheet_Soft(wb)
    If ws Is Nothing Then
        MsgBox "Summary sheet not found automatically.", vbCritical
        Exit Sub
    End If

    targetSheetName = "Summary " & Format(Date, "mmmm yyyy")
    If StrComp(ws.Name, targetSheetName, vbTextCompare) <> 0 Then
        ws.Name = targetSheetName
    End If

    targetWorkbookPath = BuildCurrentSummaryWorkbookPath(wb.FullName)
    If StrComp(NormalizePath(wb.FullName), NormalizePath(targetWorkbookPath), vbTextCompare) <> 0 Then
        wb.SaveAs Filename:=targetWorkbookPath, FileFormat:=wb.FileFormat
    End If

    gSummaryPath = wb.FullName

End Sub

Private Function BuildCurrentSummaryWorkbookPath(ByVal currentFullPath As String) As String

    Dim folderPath As String
    Dim dotPos As Long
    Dim ext As String

    folderPath = Left$(currentFullPath, InStrRev(currentFullPath, "\"))
    dotPos = InStrRev(currentFullPath, ".")

    If dotPos > 0 Then
        ext = Mid$(currentFullPath, dotPos)
    Else
        ext = ".xlsx"
    End If

    BuildCurrentSummaryWorkbookPath = folderPath & Format(Date, "mmmm yyyy") & " General Charts" & ext

End Function
