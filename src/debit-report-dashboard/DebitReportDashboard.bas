Attribute VB_Name = "DebitReportDashboard"
Option Explicit

Private Const SOURCE_SHEET_NAME As String = "Page 1"
Private Const TARGET_SHEET_NAME As String = "Debits"
Private Const GRAPHER_SHEET_NAME As String = "Grapher"
Private Const REPORT_SHEET_NAME As String = "Debit Report"
Private Const SOURCE_HEADER_ROW As Long = 17
Private Const SOURCE_FIRST_DATA_ROW As Long = 18
Private Const TARGET_HEADER_ROW As Long = 4
Private Const TARGET_FIRST_DATA_ROW As Long = 5

Public Sub ImportSourceIntoDebitsLog()
    Dim sourcePath As Variant
    Dim targetPath As Variant
    Dim sourceWb As Workbook
    Dim targetWb As Workbook
    Dim sourceWs As Worksheet
    Dim targetWs As Worksheet
    Dim sourceOpenedHere As Boolean
    Dim targetOpenedHere As Boolean
    Dim importedCount As Long
    Dim originalStatusBar As Variant

    On Error GoTo CleanFail

    targetPath = Application.GetOpenFilename( _
        FileFilter:="Excel Files (*.xlsx;*.xlsm),*.xlsx;*.xlsm", _
        Title:="Select the Debits Log workbook")
    If UserCancelled(targetPath) Then
        Exit Sub
    End If

    sourcePath = Application.GetOpenFilename( _
        FileFilter:="Excel Files (*.xls;*.xlsx;*.xlsm),*.xls;*.xlsx;*.xlsm", _
        Title:="Select the B source workbook")
    If UserCancelled(sourcePath) Then
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    originalStatusBar = Application.StatusBar
    Application.StatusBar = "Importing source data..."

    Set sourceWb = OpenWorkbookByPath(CStr(sourcePath), True, sourceOpenedHere)
    Set targetWb = OpenWorkbookByPath(CStr(targetPath), False, targetOpenedHere)

    If targetWb.ReadOnly Then
        Err.Raise vbObjectError + 1000, , "The Debits Log workbook is read-only."
    End If

    Set sourceWs = GetWorksheetOrFail(sourceWb, SOURCE_SHEET_NAME)
    Set targetWs = GetWorksheetOrFail(targetWb, TARGET_SHEET_NAME)

    importedCount = ImportStage1Data(sourceWs, sourceWb.Name, targetWs)
    BuildGrapherDashboard targetWb
    BuildDebitReportSheet targetWb
    targetWb.Save

    MsgBox importedCount & " row(s) imported into " & targetWb.Name & ".", vbInformation, "Debit Report Import"

CleanExit:
    On Error Resume Next
    If sourceOpenedHere Then
        sourceWb.Close SaveChanges:=False
    End If
    If targetOpenedHere Then
        targetWb.Activate
    End If
    Application.StatusBar = originalStatusBar
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

CleanFail:
    MsgBox Err.Description, vbExclamation, "Debit Report Import"
    Resume CleanExit
End Sub

Private Function ImportStage1Data(ByVal sourceWs As Worksheet, ByVal sourceWorkbookName As String, ByVal targetWs As Worksheet) As Long
    Dim sourceHeaders As Object
    Dim targetHeaders As Object
    Dim sourceMeta As Object
    Dim firstImportedRow As Long
    Dim sourceLastRow As Long
    Dim sourceRow As Long
    Dim targetRow As Long
    Dim headerName As Variant
    Dim copiedRows As Long

    Set sourceHeaders = BuildHeaderMap(sourceWs, SOURCE_HEADER_ROW)
    Set targetHeaders = BuildHeaderMap(targetWs, TARGET_HEADER_ROW)

    ValidateExpectedHeaders sourceHeaders, targetHeaders

    Set sourceMeta = BuildSourceMetadata(sourceWs)
    sourceLastRow = FindLastSourceRow(sourceWs, sourceHeaders)
    targetRow = FindFirstTargetRow(targetWs, targetHeaders)
    firstImportedRow = targetRow

    For sourceRow = SOURCE_FIRST_DATA_ROW To sourceLastRow
        If SourceRowHasData(sourceWs, sourceRow, sourceHeaders) Then
            EnsureTargetRowReady targetWs, targetHeaders, targetRow

            For Each headerName In sourceHeaders.Keys
                If targetHeaders.Exists(headerName) Then
                    targetWs.Cells(targetRow, CLng(targetHeaders(headerName))).value = _
                        sourceWs.Cells(sourceRow, CLng(sourceHeaders(headerName))).value
                End If
            Next headerName

            WriteMappedValue targetWs, targetHeaders, targetRow, "Debit / Credit information", sourceMeta("Debit / Credit information")
            WriteMappedValue targetWs, targetHeaders, targetRow, "Supplier Code", sourceMeta("Supplier Code")
            WriteDerivedValues targetWs, targetHeaders, targetRow, sourceMeta("Debit / Credit information")

            copiedRows = copiedRows + 1
            targetRow = targetRow + 1
        End If
    Next sourceRow

    If copiedRows = 0 Then
        Err.Raise vbObjectError + 1001, , "No populated detail rows were found in the source workbook."
    End If

    ApplyImportedRowFormat targetWs, firstImportedRow, copiedRows

    ImportStage1Data = copiedRows
End Function

Private Sub BuildGrapherDashboard(ByVal targetWb As Workbook)
    Dim dataWs As Worksheet
    Dim grapherWs As Worksheet
    Dim partSourceRange As Range
    Dim debitHouseSourceRange As Range
    Dim partReplacementsChartRange As Range
    Dim partAmountsChartRange As Range
    Dim debitHouseReplacementsChartRange As Range
    Dim debitHouseAmountsChartRange As Range
    Dim partPivotCache As pivotCache
    Dim debitHousePivotCache As pivotCache

    Set dataWs = GetWorksheetOrFail(targetWb, TARGET_SHEET_NAME)
    Set grapherWs = RecreateWorksheet(targetWb, GRAPHER_SHEET_NAME)

    Set partSourceRange = BuildFilteredPivotSourceTable(dataWs, grapherWs, "AZ1", "Mounted Part (Original Part Number)")
    Set debitHouseSourceRange = BuildFilteredPivotSourceTable(dataWs, grapherWs, "FA1", "Debit House")

    Set partPivotCache = targetWb.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=BuildPivotSourceAddressFromRange(partSourceRange))
    On Error Resume Next
    partPivotCache.MissingItemsLimit = xlMissingItemsNone
    partPivotCache.Refresh
    On Error GoTo 0

    Set debitHousePivotCache = targetWb.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=BuildPivotSourceAddressFromRange(debitHouseSourceRange))
    On Error Resume Next
    debitHousePivotCache.MissingItemsLimit = xlMissingItemsNone
    debitHousePivotCache.Refresh
    On Error GoTo 0

    CreateSummaryPivot grapherWs, partPivotCache, _
        "ptPartReplacements", "A2", _
        "Mounted Part (Original Part Number)", "Part number", _
        "Quantity of Assembled Parts", "Replacements", "#,##0"

    CreateSummaryPivot grapherWs, partPivotCache, _
        "ptPartAmounts", "M2", _
        "Mounted Part (Original Part Number)", "Part number", _
        "Charged amount", "Amount Charged", "$#,##0.00"

    CreateSummaryPivot grapherWs, debitHousePivotCache, _
        "ptDebitHouseReplacements", "A22", _
        "Debit House", "Debit House", _
        "Quantity of Assembled Parts", "Replacements", "#,##0"

    CreateSummaryPivot grapherWs, debitHousePivotCache, _
        "ptDebitHouseAmounts", "M22", _
        "Debit House", "Debit House", _
        "Charged amount", "Amount Charged", "$#,##0.00"

    Set partReplacementsChartRange = BuildChartSourceRangeFromPivot( _
        grapherWs, grapherWs.PivotTables("ptPartReplacements"), "AZ520")
    Set partAmountsChartRange = BuildChartSourceRangeFromPivot( _
        grapherWs, grapherWs.PivotTables("ptPartAmounts"), "BC520")
    Set debitHouseReplacementsChartRange = BuildChartSourceRangeFromPivot( _
        grapherWs, grapherWs.PivotTables("ptDebitHouseReplacements"), "FA520")
    Set debitHouseAmountsChartRange = BuildChartSourceRangeFromPivot( _
        grapherWs, grapherWs.PivotTables("ptDebitHouseAmounts"), "FD520")

    CreateChartFromSummaryRange grapherWs, "chPartReplacements", "D2", _
        "Warranty Replacements Per Part Numbers", _
        partReplacementsChartRange, "#,##0"

    CreateChartFromSummaryRange grapherWs, "chPartAmounts", "P2", _
        "Amount Charged By Part Number", _
        partAmountsChartRange, "$#,##0.00"

    CreateChartFromSummaryRange grapherWs, "chDebitHouseReplacements", "D22", _
        "Warranty Components Replaced By Debit House", _
        debitHouseReplacementsChartRange, "#,##0"

    CreateChartFromSummaryRange grapherWs, "chDebitHouseAmounts", "P22", _
        "Amount Charged By Debit House", _
        debitHouseAmountsChartRange, "$#,##0.00"

    partSourceRange.EntireColumn.Hidden = True
    debitHouseSourceRange.EntireColumn.Hidden = True
    partReplacementsChartRange.EntireColumn.Hidden = True
    partAmountsChartRange.EntireColumn.Hidden = True
    debitHouseReplacementsChartRange.EntireColumn.Hidden = True
    debitHouseAmountsChartRange.EntireColumn.Hidden = True

    WriteDebitHouseLegend grapherWs, "A31"
End Sub

Private Sub BuildDebitReportSheet(ByVal targetWb As Workbook)
    Dim grapherWs As Worksheet
    Dim reportWs As Worksheet

    Set grapherWs = GetWorksheetOrFail(targetWb, GRAPHER_SHEET_NAME)
    Set reportWs = RecreateWorksheet(targetWb, REPORT_SHEET_NAME)

    FormatDebitReportLayout reportWs

    CopyChartToReport grapherWs, reportWs, "chPartReplacements", "rpPartReplacements", "B10", 390, 190
    CopyChartToReport grapherWs, reportWs, "chPartAmounts", "rpPartAmounts", "N10", 390, 190
    CopyChartToReport grapherWs, reportWs, "chDebitHouseReplacements", "rpDebitHouseReplacements", "B30", 390, 190
    CopyChartToReport grapherWs, reportWs, "chDebitHouseAmounts", "rpDebitHouseAmounts", "N30", 390, 190

    WriteReportChartDescription reportWs, "B8:M8", "B22:M24", "Warranty Replacements Per Part Numbers", GetPivotDisplayRange(grapherWs.PivotTables("ptPartReplacements")), False
    WriteReportChartDescription reportWs, "N8:Y8", "N22:Y24", "Amount Charged By Part Number", GetPivotDisplayRange(grapherWs.PivotTables("ptPartAmounts")), True
    WriteReportChartDescription reportWs, "B28:M28", "B42:M44", "Warranty Components Replaced By Debit House", GetPivotDisplayRange(grapherWs.PivotTables("ptDebitHouseReplacements")), False
    WriteReportChartDescription reportWs, "N28:Y28", "N42:Y44", "Amount Charged By Debit House", GetPivotDisplayRange(grapherWs.PivotTables("ptDebitHouseAmounts")), True

    With reportWs.Range("B2:Y44")
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous

        .Borders(xlEdgeLeft).Weight = xlThin
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeRight).Weight = xlThin
        .Borders(xlEdgeBottom).Weight = xlThin

        .Borders(xlEdgeLeft).Color = RGB(208, 214, 222)
        .Borders(xlEdgeTop).Color = RGB(208, 214, 222)
        .Borders(xlEdgeRight).Color = RGB(208, 214, 222)
        .Borders(xlEdgeBottom).Color = RGB(208, 214, 222)
    End With


    With reportWs.Range("N28:Y44").Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(190, 198, 208)
    End With


    reportWs.Activate
    ApplyReportWindowSettings reportWs
End Sub

Private Sub FormatDebitReportLayout(ByVal reportWs As Worksheet)
    With reportWs
        .Cells.Clear
        .Cells.Font.Name = "Segoe UI"
        .Cells.Font.Size = 10
        .Cells.Interior.Color = RGB(255, 255, 255)

        .Columns("A").ColumnWidth = 2
        .Columns("B:M").ColumnWidth = 5.45
        .Columns("N:Y").ColumnWidth = 5.45
        .Columns("Z").ColumnWidth = 2

        .Rows("1").RowHeight = 18
        .Rows("2").RowHeight = 28
        .Rows("3").RowHeight = 8
        .Rows("4").RowHeight = 18
        .Rows("5:7").RowHeight = 20
        .Rows("8").RowHeight = 18
        .Rows("9").RowHeight = 8
        .Rows("10:21").RowHeight = 17
        .Rows("22:24").RowHeight = 20
        .Rows("25:27").RowHeight = 10
        .Rows("28").RowHeight = 18
        .Rows("29").RowHeight = 8
        .Rows("30:41").RowHeight = 17
        .Rows("42:44").RowHeight = 20

        .Range("B2:Y2").Merge
        .Range("B2").value = "Debit Report"
        .Range("B2").Font.Bold = True
        .Range("B2").Font.Size = 22
        .Range("B2").Font.Color = vbWhite
        .Range("B2").HorizontalAlignment = xlCenter
        .Range("B2").VerticalAlignment = xlCenter
        .Range("B2").Interior.Color = RGB(28, 63, 124)
        .Range("B2:Y2").Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Range("B2:Y2").Borders(xlEdgeBottom).Weight = xlThin
        .Range("B2:Y2").Borders(xlEdgeBottom).Color = RGB(18, 42, 84)

        .Range("B4:E4").Merge
        .Range("B4").value = "INTRODUCTION"
        .Range("B4").Font.Bold = True
        .Range("B4").Font.Size = 9
        .Range("B4").Font.Color = RGB(70, 89, 117)
        .Range("B4").HorizontalAlignment = xlLeft
        .Range("B4").VerticalAlignment = xlCenter

        .Range("B5:Y7").Merge
        .Range("B5").value = "This report summarizes replacement volume and charged amount by part and by debit house. Review the four panels below to identify concentration risk, the largest cost drivers, and the corrective actions that should be prioritized."
        .Range("B5").WrapText = True
        .Range("B5").VerticalAlignment = xlTop
        .Range("B5").HorizontalAlignment = xlLeft
        .Range("B5").Font.Size = 10
        .Range("B5").Font.Color = RGB(51, 51, 51)
        .Range("B5:Y7").Interior.Color = RGB(255, 255, 255)
        .Range("B5:Y7").Borders(xlEdgeTop).LineStyle = xlContinuous
        .Range("B5:Y7").Borders(xlEdgeTop).Color = RGB(212, 219, 230)
        .Range("B5:Y7").Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Range("B5:Y7").Borders(xlEdgeBottom).Color = RGB(212, 219, 230)

        FormatReportPanel reportWs, "B8:M24"
        FormatReportPanel reportWs, "N8:Y24"
        FormatReportPanel reportWs, "B28:M44"
        FormatReportPanel reportWs, "N28:Y44"

        .Range("B8:M24,N8:Y24,B28:M44,N28:Y44").Interior.Color = RGB(255, 255, 255)
        .Range("B8:Y44").Borders(xlInsideVertical).LineStyle = xlNone
        .Range("B8:Y44").Borders(xlInsideHorizontal).LineStyle = xlNone

        With .PageSetup
            .Orientation = xlLandscape
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
            .CenterHorizontally = True
            .CenterVertically = False
            .LeftMargin = Application.InchesToPoints(0.25)
            .RightMargin = Application.InchesToPoints(0.25)
            .TopMargin = Application.InchesToPoints(0.35)
            .BottomMargin = Application.InchesToPoints(0.35)
            .PrintArea = "$A$1:$Z$44"
        End With
    End With
End Sub

Private Sub FormatReportPanel(ByVal reportWs As Worksheet, ByVal panelAddress As String)
    With reportWs.Range(panelAddress)
        .Interior.Color = RGB(255, 255, 255)
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThin
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeRight).Weight = xlThin
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeLeft).Color = RGB(208, 214, 222)
        .Borders(xlEdgeTop).Color = RGB(208, 214, 222)
        .Borders(xlEdgeRight).Color = RGB(208, 214, 222)
        .Borders(xlEdgeBottom).Color = RGB(208, 214, 222)
    End With
End Sub

Private Sub CopyChartToReport(ByVal sourceWs As Worksheet, ByVal reportWs As Worksheet, ByVal sourceChartName As String, ByVal targetChartName As String, ByVal anchorCellAddress As String, ByVal chartWidth As Double, ByVal chartHeight As Double)
    Dim sourceChart As ChartObject
    Dim pastedChart As ChartObject
    Dim chartCountBefore As Long

    DeleteChartIfExists reportWs, targetChartName
    Set sourceChart = sourceWs.ChartObjects(sourceChartName)

    chartCountBefore = reportWs.ChartObjects.Count
    sourceChart.Copy
    reportWs.Paste
    If reportWs.ChartObjects.Count <= chartCountBefore Then
        Err.Raise vbObjectError + 1010, , "Unable to paste chart '" & sourceChartName & "' into " & reportWs.Name & "."
    End If

    Set pastedChart = reportWs.ChartObjects(reportWs.ChartObjects.Count)
    With pastedChart
        .Name = targetChartName
        .Left = reportWs.Range(anchorCellAddress).Left + 8
        .Top = reportWs.Range(anchorCellAddress).Top
        .Width = chartWidth
        .Height = chartHeight
        .Placement = xlMoveAndSize
    End With

    With pastedChart.Chart
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .PlotArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)

        On Error Resume Next
        .Axes(xlValue).HasMajorGridlines = True
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(226, 230, 236)
        .Axes(xlValue).MajorGridlines.Format.Line.Weight = 0.75
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(186, 194, 204)
        .Axes(xlValue).Format.Line.ForeColor.RGB = RGB(186, 194, 204)
        .chartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(28, 42, 68)
        On Error GoTo 0

        If .SeriesCollection.Count > 0 Then
            .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(31, 78, 121)
            .SeriesCollection(1).Format.Fill.Solid
            .SeriesCollection(1).Format.Line.ForeColor.RGB = RGB(21, 54, 88)
            .SeriesCollection(1).Format.Line.Weight = 0.75
        End If

        On Error GoTo 0
    End With

    Application.CutCopyMode = False
End Sub

Private Sub WriteReportChartDescription(ByVal reportWs As Worksheet, ByVal titleCellAddress As String, ByVal formulaCellAddress As String, ByVal chartTitle As String, ByVal contextRange As Range, ByVal valueIsCurrency As Boolean)
    Dim narrativeText As String
    Dim titleCell As Range
    Dim formulaCell As Range

    Set titleCell = reportWs.Range(titleCellAddress)
    Set formulaCell = reportWs.Range(formulaCellAddress)

    titleCell.UnMerge
    formulaCell.UnMerge
    titleCell.Merge
    formulaCell.Merge

    titleCell.value = chartTitle
    titleCell.Font.Bold = True
    titleCell.Font.Size = 10
    titleCell.Font.Color = RGB(34, 34, 34)
    titleCell.HorizontalAlignment = xlLeft
    titleCell.VerticalAlignment = xlCenter
    titleCell.Interior.Color = RGB(244, 247, 251)
    titleCell.Borders(xlEdgeBottom).LineStyle = xlContinuous
    titleCell.Borders(xlEdgeBottom).Color = RGB(214, 220, 228)

    narrativeText = BuildReportNarrative(contextRange, chartTitle, valueIsCurrency)
    formulaCell.value = narrativeText
    formulaCell.WrapText = True
    formulaCell.VerticalAlignment = xlTop
    formulaCell.HorizontalAlignment = xlLeft
    formulaCell.Font.Size = 9
    formulaCell.Font.Color = RGB(79, 79, 79)
    formulaCell.Interior.Color = RGB(248, 249, 251)
    formulaCell.Borders(xlEdgeTop).LineStyle = xlContinuous
    formulaCell.Borders(xlEdgeTop).Color = RGB(224, 228, 235)
    formulaCell.Rows.RowHeight = 22
End Sub

Private Sub ApplyReportWindowSettings(ByVal reportWs As Worksheet)
    On Error Resume Next
    reportWs.Parent.Windows(1).DisplayGridlines = False
    reportWs.Parent.Windows(1).DisplayHeadings = False
    reportWs.Parent.Windows(1).Zoom = 90
    On Error GoTo 0
End Sub

Private Function BuildReportNarrative(ByVal contextRange As Range, ByVal chartTitle As String, ByVal valueIsCurrency As Boolean) As String
    Dim rowIndex As Long
    Dim categoryText As String
    Dim metricValue As Double
    Dim totalValue As Double
    Dim topValue As Double
    Dim secondValue As Double
    Dim topCategory As String
    Dim categoryCount As Long
    Dim topShare As Double
    Dim concentrationText As String
    Dim actionText As String

    If contextRange Is Nothing Then
        BuildReportNarrative = "No chart data is available for " & chartTitle & "."
        Exit Function
    End If

    If contextRange.Rows.Count < 2 Then
        BuildReportNarrative = "Not enough data to summarize " & chartTitle & "."
        Exit Function
    End If

    For rowIndex = 2 To contextRange.Rows.Count
        categoryText = NormalizeText(contextRange.Cells(rowIndex, 1).value)
        If Len(categoryText) > 0 Then
            If LCase$(categoryText) <> "grand total" Then
                metricValue = ParseNumericValue(contextRange.Cells(rowIndex, 2).value)
                categoryCount = categoryCount + 1
                totalValue = totalValue + metricValue
                If metricValue >= topValue Then
                    secondValue = topValue
                    topValue = metricValue
                    topCategory = categoryText
                ElseIf metricValue > secondValue Then
                    secondValue = metricValue
                End If
            End If
        End If
    Next rowIndex

    If categoryCount = 0 Then
        BuildReportNarrative = "No populated categories were found for " & chartTitle & "."
        Exit Function
    End If

    If totalValue > 0 Then
        topShare = topValue / totalValue
    End If

    If topShare >= 0.6 Then
        concentrationText = "Risk is high because one category dominates."
        actionText = "Run a focused root-cause review on " & topCategory & ", audit top claims, and assign corrective owners with weekly targets."
    ElseIf topShare >= 0.4 Then
        concentrationText = "Risk is moderate with noticeable concentration in the top category."
        actionText = "Prioritize the top two categories, verify claim coding quality, and track weekly reduction targets."
    Else
        concentrationText = "Distribution is relatively balanced across categories."
        actionText = "Maintain control checks and monitor month-over-month shifts to prevent new spikes."
    End If

    BuildReportNarrative = "Summary: " & chartTitle & " total is " & FormatMetricValue(totalValue, valueIsCurrency) & _
        " across " & categoryCount & " categories. Top contributor is " & topCategory & " with " & _
        FormatMetricValue(topValue, valueIsCurrency) & " (" & Format$(topShare, "0.0%") & "). " & _
        concentrationText & " Recommended action: " & actionText
End Function

Private Function FormatMetricValue(ByVal metricValue As Double, ByVal valueIsCurrency As Boolean) As String
    If valueIsCurrency Then
        FormatMetricValue = Format$(metricValue, "$#,##0.00")
    Else
        FormatMetricValue = Format$(metricValue, "#,##0")
    End If
End Function

Private Function RecreateWorksheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    Dim savedAlerts As Boolean

    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0

    savedAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False

    If Not ws Is Nothing Then
        ws.Delete
    End If

    Set RecreateWorksheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    RecreateWorksheet.Name = sheetName

    Application.DisplayAlerts = savedAlerts
End Function

Private Function BuildFilteredPivotSourceTable(ByVal dataWs As Worksheet, ByVal outputWs As Worksheet, ByVal startCellAddress As String, ByVal requiredHeaderName As String) As Range
    Dim headerMap As Object
    Dim summaryData As Object
    Dim runningNumberColumn As Long
    Dim requiredColumn As Long
    Dim quantityColumn As Long
    Dim amountColumn As Long
    Dim lastRow As Long
    Dim outputData() As Variant
    Dim outputStart As Range
    Dim sortedKeys As Variant
    Dim rowNumber As Long
    Dim outputRow As Long
    Dim groupValue As String
    Dim metricValues As Variant

    Set headerMap = BuildHeaderMap(dataWs, TARGET_HEADER_ROW)
    Set summaryData = CreateObject("Scripting.Dictionary")
    summaryData.CompareMode = vbTextCompare

    If Not headerMap.Exists("Running number") Then
        Err.Raise vbObjectError + 1006, , "The target sheet is missing the 'Running number' header on row " & TARGET_HEADER_ROW & "."
    End If

    If Not headerMap.Exists(requiredHeaderName) Then
        Err.Raise vbObjectError + 1007, , "The target sheet is missing the '" & requiredHeaderName & "' header on row " & TARGET_HEADER_ROW & "."
    End If

    If Not headerMap.Exists("Quantity of Assembled Parts") Then
        Err.Raise vbObjectError + 1008, , "The target sheet is missing the 'Quantity of Assembled Parts' header on row " & TARGET_HEADER_ROW & "."
    End If

    If Not headerMap.Exists("Charged amount") Then
        Err.Raise vbObjectError + 1009, , "The target sheet is missing the 'Charged amount' header on row " & TARGET_HEADER_ROW & "."
    End If

    runningNumberColumn = CLng(headerMap("Running number"))
    requiredColumn = CLng(headerMap(requiredHeaderName))
    quantityColumn = CLng(headerMap("Quantity of Assembled Parts"))
    amountColumn = CLng(headerMap("Charged amount"))
    lastRow = dataWs.Cells(dataWs.Rows.Count, runningNumberColumn).End(xlUp).Row

    For rowNumber = TARGET_FIRST_DATA_ROW To lastRow
        groupValue = NormalizePivotGroupValue(dataWs.Cells(rowNumber, requiredColumn).value)
        If ShouldIncludePivotSourceValue(groupValue) Then
            If summaryData.Exists(groupValue) Then
                metricValues = summaryData(groupValue)
            Else
                metricValues = Array(0#, 0#)
            End If

            metricValues(0) = CDbl(metricValues(0)) + ParseNumericValue(dataWs.Cells(rowNumber, quantityColumn).value)
            metricValues(1) = CDbl(metricValues(1)) + ParseNumericValue(dataWs.Cells(rowNumber, amountColumn).value)
            summaryData(groupValue) = metricValues
        End If
    Next rowNumber

    Set outputStart = outputWs.Range(startCellAddress)
    outputStart.Resize(500, 3).Clear

    ReDim outputData(1 To summaryData.Count + 1, 1 To 3)
    outputData(1, 1) = requiredHeaderName
    outputData(1, 2) = "Quantity of Assembled Parts"
    outputData(1, 3) = "Charged amount"

    If summaryData.Count > 0 Then
        sortedKeys = GetSortedTextKeys(summaryData)
        outputRow = 2
        For rowNumber = LBound(sortedKeys) To UBound(sortedKeys)
            groupValue = CStr(sortedKeys(rowNumber))
            metricValues = summaryData(groupValue)
            outputData(outputRow, 1) = groupValue
            outputData(outputRow, 2) = CDbl(metricValues(0))
            outputData(outputRow, 3) = CDbl(metricValues(1))
            outputRow = outputRow + 1
        Next rowNumber
    End If

    outputStart.Resize(summaryData.Count + 1, 3).value = outputData

    Set BuildFilteredPivotSourceTable = outputStart.Resize(summaryData.Count + 1, 3)
End Function

Private Function GetSortedTextKeys(ByVal summaryData As Object) As Variant
    Dim sortedKeys As Variant
    Dim i As Long
    Dim j As Long
    Dim tempValue As Variant

    If summaryData.Count = 0 Then
        GetSortedTextKeys = Array()
        Exit Function
    End If

    sortedKeys = summaryData.Keys
    For i = LBound(sortedKeys) To UBound(sortedKeys) - 1
        For j = i + 1 To UBound(sortedKeys)
            If StrComp(CStr(sortedKeys(j)), CStr(sortedKeys(i)), vbTextCompare) < 0 Then
                tempValue = sortedKeys(i)
                sortedKeys(i) = sortedKeys(j)
                sortedKeys(j) = tempValue
            End If
        Next j
    Next i

    GetSortedTextKeys = sortedKeys
End Function

Private Function BuildPivotSourceAddressFromRange(ByVal sourceRange As Range) As String
    BuildPivotSourceAddressFromRange = "'" & sourceRange.Worksheet.Name & "'!" & sourceRange.Address(ReferenceStyle:=xlR1C1)
End Function

Private Function ShouldIncludePivotSourceValue(ByVal groupValue As String) As Boolean
    groupValue = LCase$(NormalizePivotGroupValue(groupValue))

    If Len(groupValue) = 0 Then
        Exit Function
    End If

    If groupValue = "(blank)" Then
        Exit Function
    End If

    ShouldIncludePivotSourceValue = True
End Function

Private Function NormalizePivotGroupValue(ByVal rawValue As Variant) As String
    Dim textValue As String
    Dim charCode As Long
    Dim i As Long
    Dim cleanedText As String

    If IsError(rawValue) Or IsEmpty(rawValue) Then
        Exit Function
    End If

    textValue = CStr(rawValue)
    textValue = Replace(textValue, vbCr, vbNullString)
    textValue = Replace(textValue, vbLf, vbNullString)
    textValue = Replace(textValue, vbTab, vbNullString)
    textValue = Replace(textValue, ChrW$(160), vbNullString)
    textValue = Replace(textValue, ChrW$(8203), vbNullString)
    textValue = Replace(textValue, ChrW$(8204), vbNullString)
    textValue = Replace(textValue, ChrW$(8205), vbNullString)
    textValue = Replace(textValue, ChrW$(65279), vbNullString)

    For i = 1 To Len(textValue)
        charCode = AscW(Mid$(textValue, i, 1))
        Select Case charCode
            Case 0 To 32, 127, 129, 141, 143, 144, 157, 5760, 8192 To 8202, 8232, 8233, 8239, 8287, 12288
                ' Skip whitespace and non-printing characters.
            Case Else
                cleanedText = cleanedText & Mid$(textValue, i, 1)
        End Select
    Next i

    NormalizePivotGroupValue = Trim$(cleanedText)
End Function

Private Sub CreateSummaryPivot(ByVal grapherWs As Worksheet, ByVal pivotCache As pivotCache, ByVal pivotName As String, ByVal destinationCell As String, ByVal rowFieldName As String, ByVal rowCaption As String, ByVal dataFieldName As String, ByVal dataCaption As String, ByVal dataNumberFormat As String)
    Dim pt As PivotTable
    Dim rowField As pivotField
    Dim dataField As pivotField
    Dim i As Long

    Set pt = pivotCache.CreatePivotTable( _
        TableDestination:="'" & grapherWs.Name & "'!" & grapherWs.Range(destinationCell).Address(ReferenceStyle:=xlR1C1), _
        TableName:=pivotName)

    With pt
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = True
        .DisplayFieldCaptions = True
        .TableStyle2 = "PivotStyleMedium2"
        .RowAxisLayout xlTabularRow
    End With

    Set rowField = pt.PivotFields(rowFieldName)
    With rowField
        .Orientation = xlRowField
        .Position = 1
        .Caption = rowCaption
        For i = 1 To 12
            .Subtotals(i) = False
        Next i
    End With

    Set dataField = pt.AddDataField(pt.PivotFields(dataFieldName), dataCaption, xlSum)
    dataField.NumberFormat = dataNumberFormat

    On Error Resume Next
    pt.pivotCache.MissingItemsLimit = xlMissingItemsNone
    pt.SaveData = False
    pt.pivotCache.Refresh
    On Error GoTo 0

    pt.ManualUpdate = False
    pt.RefreshTable
    rowField.ClearAllFilters
    HideBlankPivotItems rowField

    On Error Resume Next
    rowField.AutoSort xlDescending, dataCaption
    On Error GoTo 0

    pt.TableRange2.Columns.AutoFit
End Sub

Private Sub HideBlankPivotItems(ByVal rowField As pivotField)
    Dim pivotItem As pivotItem
    Dim visibleCount As Long

    On Error Resume Next
    For Each pivotItem In rowField.PivotItems
        If pivotItem.Visible Then
            visibleCount = visibleCount + 1
        End If
    Next pivotItem
    On Error GoTo 0

    For Each pivotItem In rowField.PivotItems
        If visibleCount <= 1 Then
            Exit For
        End If

        If IsBlankPivotItem(pivotItem) Then
            On Error Resume Next
            pivotItem.Visible = False
            If Err.Number = 0 Then
                visibleCount = visibleCount - 1
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next pivotItem
End Sub

Private Function IsBlankPivotItem(ByVal pivotItem As pivotItem) As Boolean
    Dim itemText As String

    itemText = CStr(pivotItem.Caption)
    itemText = Replace(itemText, ChrW$(160), vbNullString)
    itemText = LCase$(Trim$(itemText))

    IsBlankPivotItem = (Len(itemText) = 0 Or itemText = "(blank)")
End Function

Private Function GetPivotDisplayRange(ByVal pt As PivotTable) As Range
    Dim tableRange As Range
    Dim lastRowIndex As Long
    Dim lastLabel As String

    Set tableRange = pt.TableRange1
    If tableRange Is Nothing Then
        Exit Function
    End If

    lastRowIndex = tableRange.Rows.Count
    lastLabel = LCase$(NormalizeText(tableRange.Cells(lastRowIndex, 1).value))

    If lastLabel = "grand total" Then
        lastRowIndex = lastRowIndex - 1
    End If

    If lastRowIndex < 2 Then
        Exit Function
    End If

    Set GetPivotDisplayRange = pt.Parent.Range( _
        tableRange.Cells(1, 1), _
        tableRange.Cells(lastRowIndex, 2))
End Function

Private Function BuildChartSourceRangeFromPivot(ByVal grapherWs As Worksheet, ByVal pt As PivotTable, ByVal startCellAddress As String) As Range
    Dim sourceRange As Range
    Dim outputStart As Range
    Dim outputRange As Range
    Dim rowIndex As Long

    Set sourceRange = GetPivotDisplayRange(pt)
    If sourceRange Is Nothing Then
        Exit Function
    End If

    Set outputStart = grapherWs.Range(startCellAddress)
    outputStart.Resize(200, 2).Clear

    For rowIndex = 1 To sourceRange.Rows.Count
        outputStart.Cells(rowIndex, 1).value = sourceRange.Cells(rowIndex, 1).value
        outputStart.Cells(rowIndex, 2).value = sourceRange.Cells(rowIndex, 2).value
    Next rowIndex

    Set outputRange = outputStart.Resize(sourceRange.Rows.Count, 2)
    outputRange.Columns(2).NumberFormat = sourceRange.Columns(2).NumberFormat

    Set BuildChartSourceRangeFromPivot = outputRange
End Function

Private Sub CreatePivotChartFromCache(ByVal grapherWs As Worksheet, ByVal pivotCache As pivotCache, ByVal chartName As String, ByVal anchorCell As String, ByVal chartTitle As String, ByVal rowFieldName As String, ByVal rowCaption As String, ByVal dataFieldName As String, ByVal dataCaption As String, ByVal dataNumberFormat As String)
    Dim chartShape As Shape
    Dim chartPt As PivotTable
    Dim rowField As pivotField
    Dim dataField As pivotField
    Dim i As Long

    DeleteChartIfExists grapherWs, chartName

    grapherWs.Parent.Activate
    grapherWs.Activate
    DoEvents

    Set chartShape = pivotCache.CreatePivotChart( _
        ChartDestination:="'" & grapherWs.Name & "'!" & grapherWs.Range(anchorCell).Address(False, False), _
        XlChartType:=xlColumnClustered)

    With chartShape
        .Name = chartName
        .Left = grapherWs.Range(anchorCell).Left
        .Top = grapherWs.Range(anchorCell).Top
        .Width = 410
        .Height = 220
    End With
    Set chartPt = chartShape.Chart.PivotLayout.PivotTable

    ClearPivotLayoutFields chartPt

    With chartPt
        .ManualUpdate = True
        .ColumnGrand = False
        .RowGrand = True
        .RowAxisLayout xlTabularRow
    End With

    Set rowField = chartPt.PivotFields(rowFieldName)
    With rowField
        .Orientation = xlRowField
        .Position = 1
        .Caption = rowCaption
        For i = 1 To 12
            .Subtotals(i) = False
        Next i
    End With

    Set dataField = chartPt.AddDataField(chartPt.PivotFields(dataFieldName), dataCaption, xlSum)
    dataField.NumberFormat = dataNumberFormat

    On Error Resume Next
    chartPt.pivotCache.MissingItemsLimit = xlMissingItemsNone
    chartPt.SaveData = False
    chartPt.pivotCache.Refresh
    On Error GoTo 0

    chartPt.ManualUpdate = False
    chartPt.RefreshTable
    rowField.ClearAllFilters
    HideBlankPivotItems rowField

    On Error Resume Next
    rowField.AutoSort xlDescending, dataCaption
    With chartShape.Chart
        .HasTitle = True
        .chartTitle.Text = chartTitle
        .HasLegend = False
        .ShowAllFieldButtons = False
        .Axes(xlValue).TickLabels.NumberFormat = dataNumberFormat
        .Axes(xlCategory).TickLabelSpacing = 1
        If .SeriesCollection.Count > 0 Then
            .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(68, 114, 196)
            .SeriesCollection(1).Format.Line.Visible = msoFalse
        End If
    End With
    On Error GoTo 0
End Sub

Private Sub ClearPivotLayoutFields(ByVal pt As PivotTable)
    Dim pivotField As pivotField

    For Each pivotField In pt.PivotFields
        On Error Resume Next
        pivotField.Orientation = xlHidden
        On Error GoTo 0
    Next pivotField
End Sub

Private Function AggregateDebitsValues(ByVal dataWs As Worksheet, ByVal groupHeaderName As String, ByVal valueHeaderName As String) As Object
    Dim headerMap As Object
    Dim summaryData As Object
    Dim runningNumberColumn As Long
    Dim groupColumn As Long
    Dim valueColumn As Long
    Dim lastRow As Long
    Dim rowNumber As Long
    Dim groupKey As String
    Dim numericValue As Double

    Set headerMap = BuildHeaderMap(dataWs, TARGET_HEADER_ROW)
    Set summaryData = CreateObject("Scripting.Dictionary")
    summaryData.CompareMode = vbTextCompare

    If Not headerMap.Exists("Running number") Then
        Err.Raise vbObjectError + 1006, , "The target sheet is missing the 'Running number' header on row " & TARGET_HEADER_ROW & "."
    End If

    If Not headerMap.Exists(groupHeaderName) Then
        Err.Raise vbObjectError + 1007, , "The target sheet is missing the '" & groupHeaderName & "' header on row " & TARGET_HEADER_ROW & "."
    End If

    If Not headerMap.Exists(valueHeaderName) Then
        Err.Raise vbObjectError + 1008, , "The target sheet is missing the '" & valueHeaderName & "' header on row " & TARGET_HEADER_ROW & "."
    End If

    runningNumberColumn = CLng(headerMap("Running number"))
    groupColumn = CLng(headerMap(groupHeaderName))
    valueColumn = CLng(headerMap(valueHeaderName))
    lastRow = dataWs.Cells(dataWs.Rows.Count, runningNumberColumn).End(xlUp).Row

    For rowNumber = TARGET_FIRST_DATA_ROW To lastRow
        groupKey = NormalizeText(dataWs.Cells(rowNumber, groupColumn).value)
        If Len(groupKey) > 0 Then
            If LCase$(groupKey) <> "(blank)" Then
                numericValue = ParseNumericValue(dataWs.Cells(rowNumber, valueColumn).value)
                If summaryData.Exists(groupKey) Then
                    summaryData(groupKey) = CDbl(summaryData(groupKey)) + numericValue
                Else
                    summaryData.Add groupKey, numericValue
                End If
            End If
        End If
    Next rowNumber

    Set AggregateDebitsValues = summaryData
End Function

Private Function WriteSummaryTable(ByVal grapherWs As Worksheet, ByVal startCellAddress As String, ByVal keyHeaderCaption As String, ByVal valueHeaderCaption As String, ByVal summaryData As Object, ByVal valueNumberFormat As String) As Range
    Dim startCell As Range
    Dim tableRange As Range
    Dim chartRange As Range
    Dim sortedKeys As Variant
    Dim dataCount As Long
    Dim keyIndex As Long
    Dim currentKey As Variant

    Set startCell = grapherWs.Range(startCellAddress)
    startCell.Resize(250, 2).Clear

    startCell.Cells(1, 1).value = keyHeaderCaption
    startCell.Cells(1, 2).value = valueHeaderCaption

    If summaryData.Count > 0 Then
        sortedKeys = GetSortedSummaryKeys(summaryData)
        For keyIndex = LBound(sortedKeys) To UBound(sortedKeys)
            currentKey = sortedKeys(keyIndex)
            startCell.Offset(dataCount + 1, 0).value = currentKey
            startCell.Offset(dataCount + 1, 1).value = CDbl(summaryData(currentKey))
            dataCount = dataCount + 1
        Next keyIndex

        startCell.Offset(dataCount + 1, 0).value = "Grand Total"
        startCell.Offset(dataCount + 1, 1).FormulaR1C1 = "=SUM(R[-" & dataCount & "]C:R[-1]C)"

        Set tableRange = startCell.Resize(dataCount + 2, 2)
        Set chartRange = startCell.Resize(dataCount + 1, 2)
    Else
        Set tableRange = startCell.Resize(1, 2)
    End If

    FormatSummaryTable tableRange, valueNumberFormat

    If Not chartRange Is Nothing Then
        Set WriteSummaryTable = chartRange
    End If
End Function

Private Function GetSortedSummaryKeys(ByVal summaryData As Object) As Variant
    Dim sortedKeys As Variant
    Dim i As Long
    Dim j As Long
    Dim tempValue As Variant

    If summaryData.Count = 0 Then
        GetSortedSummaryKeys = Array()
        Exit Function
    End If

    sortedKeys = summaryData.Keys
    For i = LBound(sortedKeys) To UBound(sortedKeys) - 1
        For j = i + 1 To UBound(sortedKeys)
            If CDbl(summaryData(sortedKeys(j))) > CDbl(summaryData(sortedKeys(i))) Then
                tempValue = sortedKeys(i)
                sortedKeys(i) = sortedKeys(j)
                sortedKeys(j) = tempValue
            ElseIf CDbl(summaryData(sortedKeys(j))) = CDbl(summaryData(sortedKeys(i))) Then
                If StrComp(CStr(sortedKeys(j)), CStr(sortedKeys(i)), vbTextCompare) < 0 Then
                    tempValue = sortedKeys(i)
                    sortedKeys(i) = sortedKeys(j)
                    sortedKeys(j) = tempValue
                End If
            End If
        Next j
    Next i

    GetSortedSummaryKeys = sortedKeys
End Function

Private Sub FormatSummaryTable(ByVal tableRange As Range, ByVal valueNumberFormat As String)
    If tableRange Is Nothing Then
        Exit Sub
    End If

    With tableRange
        .Columns(2).NumberFormat = valueNumberFormat
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Columns.AutoFit
    End With

    With tableRange.Rows(1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(68, 114, 196)
    End With

    If tableRange.Rows.Count > 1 Then
        tableRange.Rows(tableRange.Rows.Count).Font.Bold = True
    End If
End Sub

Private Function ParseNumericValue(ByVal rawValue As Variant) As Double
    Dim textValue As String

    If IsError(rawValue) Or IsEmpty(rawValue) Then
        Exit Function
    End If

    If IsNumeric(rawValue) Then
        ParseNumericValue = CDbl(rawValue)
        Exit Function
    End If

    textValue = NormalizeText(rawValue)
    textValue = Replace(textValue, "$", vbNullString)
    textValue = Replace(textValue, ",", vbNullString)
    textValue = Replace(textValue, "(", "-")
    textValue = Replace(textValue, ")", vbNullString)

    If Len(textValue) > 0 Then
        If IsNumeric(textValue) Then
            ParseNumericValue = CDbl(textValue)
        End If
    End If
End Function

Private Sub CreateChartFromSummaryRange(ByVal grapherWs As Worksheet, ByVal chartName As String, ByVal anchorCell As String, ByVal chartTitle As String, ByVal sourceRange As Range, ByVal valueNumberFormat As String)
    Dim chartObj As ChartObject
    Dim stepName As String

    If sourceRange Is Nothing Then
        Exit Sub
    End If

    If sourceRange.Rows.Count < 2 Or sourceRange.Columns.Count < 2 Then
        Exit Sub
    End If

    DeleteChartIfExists grapherWs, chartName

    On Error GoTo CleanFail

    stepName = "activate and select source"
    grapherWs.Parent.Activate
    grapherWs.Activate
    sourceRange.Select

    stepName = "create chart object"
    Set chartObj = grapherWs.ChartObjects.Add( _
        Left:=grapherWs.Range(anchorCell).Left, _
        Top:=grapherWs.Range(anchorCell).Top, _
        Width:=410, _
        Height:=220)

    chartObj.Name = chartName

    With chartObj.Chart
        stepName = "chart wizard"
        .ChartWizard _
            Source:=Selection, _
            Gallery:=xlColumn, _
            PlotBy:=xlColumns, _
            CategoryLabels:=1, _
            SeriesLabels:=1, _
            HasLegend:=False, _
            Title:=chartTitle

        stepName = "set chart type"
        .ChartType = xlColumnClustered

        stepName = "set chart titles"
        .HasTitle = True
        .chartTitle.Text = chartTitle
        .HasLegend = False
        .PlotVisibleOnly = False

        stepName = "format axes"
        On Error Resume Next
        .Axes(xlValue).TickLabels.NumberFormat = valueNumberFormat
        .Axes(xlCategory).TickLabelSpacing = 1
        On Error GoTo 0

        stepName = "format series"
        If .SeriesCollection.Count > 0 Then
            .SeriesCollection(1).Format.Fill.ForeColor.RGB = RGB(68, 114, 196)
            .SeriesCollection(1).Format.Line.Visible = msoFalse
        End If
    End With

CleanExit:
    Exit Sub

CleanFail:
    Err.Raise Err.Number, "CreateChartFromSummaryRange", _
        "CreateChartFromSummaryRange failed (" & chartName & ") at step: " & stepName & vbCrLf & _
        "Source range: " & sourceRange.Address(False, False) & vbCrLf & _
        Err.Description
End Sub

Private Sub DeleteChartIfExists(ByVal ws As Worksheet, ByVal chartName As String)
    On Error Resume Next
    ws.ChartObjects(chartName).Delete
    ws.Shapes(chartName).Delete
    On Error GoTo 0
End Sub

Private Sub WriteDebitHouseLegend(ByVal grapherWs As Worksheet, ByVal startCellAddress As String)
    Dim items As Variant
    Dim i As Long
    Dim startCell As Range

    items = Array( _
        "Code A - Region 1", _
        "Code B - Region 2", _
        "Code C - Region 3", _
        "Code D - Region 4")

    Set startCell = grapherWs.Range(startCellAddress)

    For i = LBound(items) To UBound(items)
        startCell.Offset(i, 0).value = items(i)
    Next i

    startCell.Resize(UBound(items) - LBound(items) + 1, 1).Columns(1).AutoFit
End Sub

Private Function BuildHeaderMap(ByVal ws As Worksheet, ByVal headerRow As Long) As Object
    Dim headerMap As Object
    Dim lastColumn As Long
    Dim columnIndex As Long
    Dim headerName As String

    Set headerMap = CreateObject("Scripting.Dictionary")
    headerMap.CompareMode = vbTextCompare

    lastColumn = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    For columnIndex = 1 To lastColumn
        headerName = NormalizeText(ws.Cells(headerRow, columnIndex).value)
        If Len(headerName) > 0 Then
            If Not headerMap.Exists(headerName) Then
                headerMap.Add headerName, columnIndex
            End If
        End If
    Next columnIndex

    Set BuildHeaderMap = headerMap
End Function

Private Function BuildSourceMetadata(ByVal sourceWs As Worksheet) As Object
    Dim metadata As Object

    Set metadata = CreateObject("Scripting.Dictionary")
    metadata.CompareMode = vbTextCompare

    metadata.Add "Debit / Credit information", ReadLabeledValue(sourceWs, "Debit / Credit information")
    metadata.Add "Supplier Code", ReadLabeledValue(sourceWs, "Supplier Code")

    Set BuildSourceMetadata = metadata
End Function

Private Sub ValidateExpectedHeaders(ByVal sourceHeaders As Object, ByVal targetHeaders As Object)
    If Not sourceHeaders.Exists("Running number") Then
        Err.Raise vbObjectError + 1002, , "The source sheet is missing the 'Running number' header on row " & SOURCE_HEADER_ROW & "."
    End If

    If Not targetHeaders.Exists("No.") Then
        Err.Raise vbObjectError + 1003, , "The target sheet is missing the 'No.' header on row " & TARGET_HEADER_ROW & "."
    End If

    If Not targetHeaders.Exists("Running number") Then
        Err.Raise vbObjectError + 1004, , "The target sheet is missing the 'Running number' header on row " & TARGET_HEADER_ROW & "."
    End If
End Sub

Private Function FindLastSourceRow(ByVal sourceWs As Worksheet, ByVal sourceHeaders As Object) As Long
    Dim lastRow As Long

    lastRow = sourceWs.UsedRange.Row + sourceWs.UsedRange.Rows.Count - 1
    Do While lastRow >= SOURCE_FIRST_DATA_ROW
        If SourceRowHasData(sourceWs, lastRow, sourceHeaders) Then
            Exit Do
        End If
        lastRow = lastRow - 1
    Loop

    FindLastSourceRow = lastRow
End Function

Private Function SourceRowHasData(ByVal sourceWs As Worksheet, ByVal rowNumber As Long, ByVal sourceHeaders As Object) As Boolean
    Dim headerName As Variant
    Dim cellValue As Variant

    For Each headerName In sourceHeaders.Keys
        cellValue = sourceWs.Cells(rowNumber, CLng(sourceHeaders(headerName))).value
        If ValueExists(cellValue) Then
            SourceRowHasData = True
            Exit Function
        End If
    Next headerName
End Function

Private Function FindFirstTargetRow(ByVal targetWs As Worksheet, ByVal targetHeaders As Object) As Long
    Dim runningNumberColumn As Long
    Dim noColumn As Long
    Dim lastTemplateRow As Long
    Dim rowNumber As Long

    runningNumberColumn = CLng(targetHeaders("Running number"))
    noColumn = CLng(targetHeaders("No."))
    lastTemplateRow = targetWs.Cells(targetWs.Rows.Count, noColumn).End(xlUp).Row

    For rowNumber = TARGET_FIRST_DATA_ROW To lastTemplateRow
        If Not ValueExists(targetWs.Cells(rowNumber, runningNumberColumn).value) Then
            FindFirstTargetRow = rowNumber
            Exit Function
        End If
    Next rowNumber

    FindFirstTargetRow = lastTemplateRow + 1
End Function

Private Sub EnsureTargetRowReady(ByVal targetWs As Worksheet, ByVal targetHeaders As Object, ByVal rowNumber As Long)
    Dim noColumn As Long
    Dim lastTemplateRow As Long

    noColumn = CLng(targetHeaders("No."))
    lastTemplateRow = targetWs.Cells(targetWs.Rows.Count, noColumn).End(xlUp).Row

    If rowNumber > lastTemplateRow Then
        targetWs.Rows(rowNumber - 1).Copy
        targetWs.Rows(rowNumber).PasteSpecial Paste:=xlPasteFormats
        targetWs.Rows(rowNumber).PasteSpecial Paste:=xlPasteValidation
        Application.CutCopyMode = False
        targetWs.Rows(rowNumber).ClearContents
    End If

    If Not ValueExists(targetWs.Cells(rowNumber, noColumn).value) Then
        targetWs.Cells(rowNumber, noColumn).value = GetNextNumber(targetWs, noColumn, rowNumber)
    End If
End Sub

Private Sub ApplyImportedRowFormat(ByVal targetWs As Worksheet, ByVal firstImportedRow As Long, ByVal rowCount As Long)
    Dim formatRow As Long
    Dim lastImportedRow As Long
    Dim lastUsedColumn As Long
    Dim sourceRange As Range
    Dim targetRange As Range
    Dim rowNumber As Long

    If rowCount <= 0 Then
        Exit Sub
    End If

    formatRow = firstImportedRow - 1
    If formatRow < TARGET_FIRST_DATA_ROW Then
        formatRow = TARGET_FIRST_DATA_ROW
    End If

    lastImportedRow = firstImportedRow + rowCount - 1
    lastUsedColumn = targetWs.Cells(TARGET_HEADER_ROW, targetWs.Columns.Count).End(xlToLeft).Column

    Set sourceRange = targetWs.Range(targetWs.Cells(formatRow, 1), targetWs.Cells(formatRow, lastUsedColumn))
    Set targetRange = targetWs.Range(targetWs.Cells(firstImportedRow, 1), targetWs.Cells(lastImportedRow, lastUsedColumn))

    sourceRange.Copy
    targetRange.PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    For rowNumber = firstImportedRow To lastImportedRow
        targetWs.Rows(rowNumber).RowHeight = targetWs.Rows(formatRow).RowHeight
    Next rowNumber

    ApplyDateFormatByHeader targetWs, firstImportedRow, lastImportedRow, formatRow, "Production Date"
    ApplyDateFormatByHeader targetWs, firstImportedRow, lastImportedRow, formatRow, "Reception date/Repair date"
    ApplyDateFormatByHeader targetWs, firstImportedRow, lastImportedRow, formatRow, "register/install date"
End Sub

Private Sub ApplyDateFormatByHeader(ByVal targetWs As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal formatRow As Long, ByVal headerName As String)
    Dim headerMap As Object
    Dim cell As Range
    Dim columnIndex As Long
    Dim parsedDate As Date
    Dim templateCell As Range
    Dim targetRange As Range

    Set headerMap = BuildHeaderMap(targetWs, TARGET_HEADER_ROW)
    If Not headerMap.Exists(headerName) Then
        Exit Sub
    End If

    columnIndex = CLng(headerMap(headerName))
    Set templateCell = targetWs.Cells(formatRow, columnIndex)
    Set targetRange = targetWs.Range(targetWs.Cells(firstRow, columnIndex), targetWs.Cells(lastRow, columnIndex))

    For Each cell In targetRange.Cells
        If TryParseWorksheetDate(cell.value, parsedDate) Then
            cell.value = parsedDate
        End If
    Next cell

    targetRange.NumberFormat = "yyyy-mm-dd"
    targetRange.HorizontalAlignment = ResolveDateAlignment(templateCell)
    targetRange.VerticalAlignment = templateCell.VerticalAlignment
End Sub

Private Function ResolveDateAlignment(ByVal templateCell As Range) As Long
    If templateCell.HorizontalAlignment <> xlGeneral Then
        ResolveDateAlignment = templateCell.HorizontalAlignment
        Exit Function
    End If

    If VarType(templateCell.value) = vbString Then
        ResolveDateAlignment = xlLeft
    Else
        ResolveDateAlignment = xlGeneral
    End If
End Function

Private Sub WriteDerivedValues(ByVal targetWs As Worksheet, ByVal targetHeaders As Object, ByVal rowNumber As Long, ByVal debitInfoValue As Variant)
    Dim claimKey As String
    Dim vinValue As String

    claimKey = GetTextByHeader(targetWs, targetHeaders, rowNumber, "Claim Identification Key")
    vinValue = GetTextByHeader(targetWs, targetHeaders, rowNumber, "VIN")

    WriteMappedValue targetWs, targetHeaders, rowNumber, "Country", ExtractCountryFromClaimKey(claimKey)
    WriteMappedValue targetWs, targetHeaders, rowNumber, "Vehicle", ExtractVehicleCode(claimKey, vinValue)
    WriteMappedValue targetWs, targetHeaders, rowNumber, "Debit House", ExtractDebitHouseFromDebitInfo(debitInfoValue)
End Sub

Private Function GetTextByHeader(ByVal targetWs As Worksheet, ByVal targetHeaders As Object, ByVal rowNumber As Long, ByVal headerName As String) As String
    If targetHeaders.Exists(headerName) Then
        GetTextByHeader = NormalizeText(targetWs.Cells(rowNumber, CLng(targetHeaders(headerName))).value)
    End If
End Function

Private Function ExtractCountryFromClaimKey(ByVal claimKey As String) As String
    claimKey = NormalizeText(claimKey)
    If Len(claimKey) >= 3 Then
        ExtractCountryFromClaimKey = UCase$(Left$(claimKey, 3))
    End If
End Function

Private Function ExtractVehicleCode(ByVal claimKey As String, ByVal vinValue As String) As String
    Dim vinText As String

    vinText = ExtractVinFromClaimKey(claimKey)
    If Len(vinText) = 0 Then
        vinText = NormalizeText(vinValue)
    End If

    If Len(vinText) >= 8 Then
        ExtractVehicleCode = UCase$(Mid$(vinText, 7, 2))
    End If
End Function

Private Function ExtractVinFromClaimKey(ByVal claimKey As String) As String
    Dim claimParts() As String

    claimKey = NormalizeText(claimKey)
    If Len(claimKey) = 0 Then
        Exit Function
    End If

    claimParts = Split(claimKey, "-")
    If UBound(claimParts) >= 2 Then
        ExtractVinFromClaimKey = NormalizeText(claimParts(2))
    End If
End Function

Private Function ExtractDebitHouseFromDebitInfo(ByVal debitInfoValue As Variant) As String
    Dim textValue As String

    textValue = UCase$(Replace(NormalizeText(debitInfoValue), " ", vbNullString))
    If Len(textValue) >= 5 Then
        ExtractDebitHouseFromDebitInfo = Left$(textValue, 5)
    End If
End Function

Private Function TryParseWorksheetDate(ByVal rawValue As Variant, ByRef parsedDate As Date) As Boolean
    Dim textValue As String
    Dim dateParts() As String

    If IsDate(rawValue) Then
        parsedDate = CDate(rawValue)
        TryParseWorksheetDate = True
        Exit Function
    End If

    textValue = NormalizeText(rawValue)
    If Len(textValue) = 0 Then
        Exit Function
    End If

    textValue = Replace(textValue, ".", "/")
    If IsDate(textValue) Then
        parsedDate = CDate(textValue)
        TryParseWorksheetDate = True
        Exit Function
    End If

    If InStr(textValue, "-") > 0 Then
        dateParts = Split(textValue, "-")
        If UBound(dateParts) = 2 Then
            If Len(dateParts(0)) = 4 Then
                parsedDate = DateSerial(CLng(dateParts(0)), CLng(dateParts(1)), CLng(dateParts(2)))
                TryParseWorksheetDate = True
            End If
        End If
    End If
End Function

Private Function GetNextNumber(ByVal targetWs As Worksheet, ByVal noColumn As Long, ByVal rowNumber As Long) As Long
    Dim previousRow As Long

    For previousRow = rowNumber - 1 To TARGET_FIRST_DATA_ROW Step -1
        If ValueExists(targetWs.Cells(previousRow, noColumn).value) Then
            GetNextNumber = CLng(targetWs.Cells(previousRow, noColumn).value) + 1
            Exit Function
        End If
    Next previousRow

    GetNextNumber = 1
End Function

Private Function ReadLabeledValue(ByVal ws As Worksheet, ByVal labelText As String) As Variant
    Dim rowNumber As Long
    Dim currentLabel As String

    For rowNumber = 1 To SOURCE_HEADER_ROW - 1
        currentLabel = NormalizeText(ws.Cells(rowNumber, 1).value)
        If StrComp(currentLabel, NormalizeText(labelText), vbTextCompare) = 0 Then
            ReadLabeledValue = ws.Cells(rowNumber, 2).value
            Exit Function
        End If
    Next rowNumber
End Function

Private Sub WriteMappedValue(ByVal targetWs As Worksheet, ByVal targetHeaders As Object, ByVal rowNumber As Long, ByVal headerName As String, ByVal headerValue As Variant)
    If targetHeaders.Exists(headerName) Then
        targetWs.Cells(rowNumber, CLng(targetHeaders(headerName))).value = headerValue
    End If
End Sub

Private Function OpenWorkbookByPath(ByVal filePath As String, ByVal openReadOnly As Boolean, ByRef openedHere As Boolean) As Workbook
    Dim wb As Workbook

    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, filePath, vbTextCompare) = 0 Then
            Set OpenWorkbookByPath = wb
            openedHere = False
            Exit Function
        End If
    Next wb

    Set OpenWorkbookByPath = Application.Workbooks.Open(Filename:=filePath, ReadOnly:=openReadOnly)
    openedHere = True
End Function

Private Function GetWorksheetOrFail(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetWorksheetOrFail = wb.Worksheets(sheetName)
    On Error GoTo 0

    If GetWorksheetOrFail Is Nothing Then
        Err.Raise vbObjectError + 1005, , "Worksheet '" & sheetName & "' was not found in " & wb.Name & "."
    End If
End Function

Private Function NormalizeText(ByVal value As Variant) As String
    Dim textValue As String

    If IsError(value) Or IsEmpty(value) Then
        Exit Function
    End If

    textValue = CStr(value)
    textValue = Replace(textValue, vbCr, " ")
    textValue = Replace(textValue, vbLf, " ")
    NormalizeText = Application.WorksheetFunction.Trim(textValue)
End Function

Private Function ValueExists(ByVal value As Variant) As Boolean
    If IsError(value) Then
        ValueExists = True
        Exit Function
    End If

    Select Case VarType(value)
        Case vbEmpty
            ValueExists = False
        Case vbString
            ValueExists = Len(Trim$(CStr(value))) > 0
        Case Else
            ValueExists = True
    End Select
End Function

Private Function UserCancelled(ByVal selectedPath As Variant) As Boolean
    UserCancelled = (VarType(selectedPath) = vbBoolean And selectedPath = False)
End Function
