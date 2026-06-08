Attribute VB_Name = "ReworkPivotCharts"
Option Explicit

Public Sub Run_Pivot_On_Target_File()
    On Error GoTo EH

    Dim filePath As String
    Dim wbTarget As Workbook

    filePath = PickTargetWorkbookPath()
    If Len(filePath) = 0 Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbTarget = Workbooks.Open(filePath)

    ' 1) Build pivots/charts from source
    Create_Pivot_And_Chart_On_File wbTarget, False

    ' 2) Build QC stacked charts and unify Y-axis max
    Build_All_Charts_And_Unify_YMax wbTarget

    wbTarget.Save

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "Process Completed Successfully.", vbInformation
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Hidden helper runner (not shown in Macro list)
Private Sub Run_QC_Charts_Only_On_Target_File()
    On Error GoTo EH

    Dim filePath As String
    Dim wbTarget As Workbook

    filePath = PickTargetWorkbookPath()
    If Len(filePath) = 0 Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbTarget = Workbooks.Open(filePath)

    Build_All_Charts_And_Unify_YMax wbTarget

    wbTarget.Save

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "Completed: charts created and Y-axis unified.", vbInformation
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

Private Function PickTargetWorkbookPath() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = "Select target workbook"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xlsx;*.xlsm;*.xls"
        If .Show <> -1 Then Exit Function
        PickTargetWorkbookPath = .SelectedItems(1)
    End With
End Function

Public Sub Create_Pivot_And_Chart_On_File(ByVal wb As Workbook, Optional ByVal showDoneMessage As Boolean = True)

    Dim wsSource As Worksheet
    Dim wsPivot As Worksheet
    Dim lastRow As Long
    Dim srcRange As Range
    Dim pCache As PivotCache
    Dim pTable As PivotTable
    Dim pTable2 As PivotTable
    Dim pChart As ChartObject
    Dim s As Series

    Dim lines As Variant
    Dim i As Integer
    Dim sheetName As String

    ' OP lists
    Dim opsAll As Variant
    Dim opsShort As Variant
    Dim allowedOps As Variant
    Dim pf As PivotField
    Dim pi As PivotItem
    Dim j As Integer
    Dim found As Boolean

    Set wsSource = wb.Worksheets(1)

    ' Find the last used row based on column A
    lastRow = wsSource.Cells(wsSource.Rows.Count, "A").End(xlUp).Row

    ' Use only A to S
    Set srcRange = wsSource.Range("A1:S" & lastRow)

    ' Lines to create
    lines = Array("1", "2", "3", "4", "5", "6", "A", "B", "C")

    ' OP fixed lists
    opsAll = Array("OP#10", "OP#20", "OP#30", "OP#40", _
                   "OP#50", "OP#55", "OP#60", "OP#70", _
                   "OP#80", "OP#90")

    ' A/B/C only
    opsShort = Array("OP#10", "OP#20", "OP#30", "OP#40", _
                     "OP#55", "OP#60", "OP#70")

    For i = LBound(lines) To UBound(lines)

        sheetName = "Pivot_Line_" & lines(i)

        ' Delete sheet if it exists
        On Error Resume Next
        Application.DisplayAlerts = False
        wb.Sheets(sheetName).Delete
        Application.DisplayAlerts = True
        On Error GoTo 0

        ' Create new sheet
        Set wsPivot = wb.Sheets.Add
        wsPivot.Name = sheetName

        ' Create Pivot Cache
        Set pCache = wb.PivotCaches.Create( _
            SourceType:=xlDatabase, _
            SourceData:=srcRange)

        ' PIVOT 1
        Set pTable = pCache.CreatePivotTable( _
            TableDestination:=wsPivot.Range("A3"), _
            TableName:="NG_Pivot_" & CStr(lines(i)))

        With pTable
            .PivotFields(wsSource.Cells(1, 1).Value).Orientation = xlPageField
            .PivotFields(wsSource.Cells(1, 6).Value).Orientation = xlRowField
            .AddDataField .PivotFields(wsSource.Cells(1, 11).Value), "Count", xlCount
            .PivotFields(wsSource.Cells(1, 6).Value).ShowAllItems = True
            .NullString = "0"
        End With

        pTable.PivotFields(wsSource.Cells(1, 1).Value).CurrentPage = CStr(lines(i))

        If CStr(lines(i)) = "A" Or CStr(lines(i)) = "B" Or CStr(lines(i)) = "C" Then
            allowedOps = opsShort
        Else
            allowedOps = opsAll
        End If

        Set pf = pTable.PivotFields(wsSource.Cells(1, 6).Value)
        On Error Resume Next
        pf.PivotItems("(blank)").Visible = False
        On Error GoTo 0

        For Each pi In pf.PivotItems
            found = False

            For j = LBound(allowedOps) To UBound(allowedOps)
                If pi.Name = allowedOps(j) Then
                    found = True
                    Exit For
                End If
            Next j

            On Error Resume Next
            pi.Visible = found
            On Error GoTo 0
        Next pi

        pTable.RefreshTable

        ' PIVOT 2
        Set pTable2 = pCache.CreatePivotTable( _
            TableDestination:=wsPivot.Range("A20"), _
            TableName:="TAG_Pivot_" & CStr(lines(i)))

        With pTable2
            .PivotFields(wsSource.Cells(1, 1).Value).Orientation = xlPageField
            .PivotFields(wsSource.Cells(1, 1).Value).CurrentPage = CStr(lines(i))

            .PivotFields(wsSource.Cells(1, 6).Value).Orientation = xlColumnField
            .PivotFields("Station 1(NG Part Registration)  Work History").Orientation = xlRowField

            .AddDataField .PivotFields("TAG Number"), "Count of TAG Number", xlCount

            .PivotFields(wsSource.Cells(1, 6).Value).ShowAllItems = True
            .NullString = "0"

            On Error Resume Next
            .PivotFields(wsSource.Cells(1, 6).Value).PivotItems("(blank)").Visible = False
            On Error GoTo 0
        End With

        pTable2.RefreshTable

        ' PIVOT 3
        Create_Pivot3_From_Pivot2 wsPivot, pTable2, CStr(lines(i)), allowedOps

        ' CHART 1 (based on Pivot 1)
        Set pChart = wsPivot.ChartObjects.Add(Left:=350, Width:=600, Top:=50, Height:=400)

        With pChart.Chart
            .SetSourceData pTable.TableRange1
            .chartType = xlColumnClustered
            .HasTitle = True
            .ChartTitle.Text = "Line " & CStr(lines(i)) & " - By Operation"

            For Each s In .SeriesCollection
                s.HasDataLabels = True
                s.DataLabels.ShowValue = True
                s.DataLabels.Position = xlLabelPositionOutsideEnd
            Next s
        End With

        wsPivot.Columns.AutoFit
    Next i

    If showDoneMessage Then
        MsgBox "Pivot + Charts created for Line 1-6 and A/B/C.", vbInformation
    End If
End Sub

Private Sub Create_Pivot3_From_Pivot2(ByVal wsPivot As Worksheet, ByVal pTable2 As PivotTable, ByVal lineValue As String, ByVal allowedOps As Variant)

    Dim rngPT As Range
    Dim firstDataRow As Long, lastDataRow As Long
    Dim firstCol As Long, lastCol As Long
    Dim r As Long, c As Long

    Dim rowLabel As String
    Dim category As String
    Dim opName As String
    Dim v As Variant

    Dim dict As Object
    Dim key As String

    Dim startRow As Long
    Dim outRow As Long

    Dim srcTopLeft As Range
    Dim srcRange As Range

    Dim pCache3 As PivotCache
    Dim pTable3 As PivotTable

    Dim k As Variant
    Dim parts() As String

    startRow = 60
    wsPivot.Range("A" & startRow & ":H2000").Clear

    Set rngPT = pTable2.TableRange1

    firstDataRow = rngPT.Row + 2
    lastDataRow = rngPT.Row + rngPT.Rows.Count - 2
    firstCol = rngPT.Column + 1
    lastCol = rngPT.Column + rngPT.Columns.Count - 2

    Set dict = CreateObject("Scripting.Dictionary")

    For r = firstDataRow To lastDataRow

        rowLabel = Trim(CStr(wsPivot.Cells(r, rngPT.Column).Value))
        If Len(rowLabel) = 0 Then GoTo NextRow

        category = Get_After_Slash(rowLabel)

        For c = firstCol To lastCol

            opName = Trim(CStr(wsPivot.Cells(rngPT.Row + 1, c).Value))

            If Len(opName) = 0 Then GoTo NextCol
            If UCase$(opName) = "GRAND TOTAL" Then GoTo NextCol
            If opName = "(blank)" Then GoTo NextCol

            v = wsPivot.Cells(r, c).Value

            If IsNumeric(v) Then
                key = category & "||" & opName
                If dict.Exists(key) Then
                    dict(key) = dict(key) + CDbl(v)
                Else
                    dict.Add key, CDbl(v)
                End If
            End If

NextCol:
        Next c

NextRow:
    Next r

    wsPivot.Cells(startRow, 1).Value = "NG CATEGORY"
    wsPivot.Cells(startRow, 2).Value = "NG Operation"
    wsPivot.Cells(startRow, 3).Value = "VALUE"

    outRow = startRow + 1

    For Each k In dict.Keys
        parts = Split(CStr(k), "||")
        wsPivot.Cells(outRow, 1).Value = parts(0)
        wsPivot.Cells(outRow, 2).Value = parts(1)
        wsPivot.Cells(outRow, 3).Value = dict(k)
        outRow = outRow + 1
    Next k

    Set srcTopLeft = wsPivot.Cells(startRow, 1)
    Set srcRange = wsPivot.Range(srcTopLeft, wsPivot.Cells(outRow - 1, 3))

    On Error Resume Next
    wsPivot.PivotTables("NG_Pivot3_" & lineValue).TableRange2.Clear
    On Error GoTo 0

    Set pCache3 = wsPivot.Parent.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=srcRange)

    Set pTable3 = pCache3.CreatePivotTable( _
        TableDestination:=wsPivot.Range("E" & startRow), _
        TableName:="NG_Pivot3_" & lineValue)

    With pTable3

        .PivotFields("NG CATEGORY").Orientation = xlRowField
        .PivotFields("NG Operation").Orientation = xlColumnField
        .AddDataField .PivotFields("VALUE"), "Count of TAG Number", xlSum
        .NullString = "0"
        .PivotFields("NG Operation").ShowAllItems = True

        Dim pfOp As PivotField
        Dim it As PivotItem
        Dim keep As Boolean
        Dim idx As Long

        Set pfOp = .PivotFields("NG Operation")

        On Error Resume Next
        pfOp.PivotItems("(blank)").Visible = False
        On Error GoTo 0

        For Each it In pfOp.PivotItems

            keep = False
            For idx = LBound(allowedOps) To UBound(allowedOps)
                If it.Name = CStr(allowedOps(idx)) Then
                    keep = True
                    Exit For
                End If
            Next idx

            On Error Resume Next
            it.Visible = keep
            On Error GoTo 0
        Next it

    End With

    pTable3.RefreshTable

    On Error Resume Next
    pTable3.PivotFields("NG CATEGORY").AutoSort xlDescending, "Count of TAG Number"
    On Error GoTo 0

End Sub

Private Function Get_After_Slash(ByVal txt As String) As String

    Dim p As Long
    p = InStr(1, txt, "/", vbTextCompare)

    If p > 0 Then
        Get_After_Slash = Trim(Mid$(txt, p + 1))
    Else
        Get_After_Slash = Trim(txt)
    End If

End Function

' =========================================================
' MAIN: Create charts on all sheets in the target workbook,
' then unify Y-axis max across all QC charts
' =========================================================
Private Sub Build_All_Charts_And_Unify_YMax(ByVal wb As Workbook)

    Dim ws As Worksheet
    Dim targetPivot As PivotTable
    Dim chObj As ChartObject
    Dim tempRange As Range
    Dim dataRange As Range
    Dim s As Series
    Dim yMaxGlobal As Double

    ' 1) Build the stacked chart on each sheet (Pivot in E60:M90)
    For Each ws In wb.Worksheets

        Set targetPivot = GetPivotInRange(ws, "E60:M90")

        If Not targetPivot Is Nothing Then

            ws.Range("Z1:ZZ300").Clear

            targetPivot.TableRange2.Copy
            ws.Range("Z1").PasteSpecial xlPasteValues

            Set tempRange = ws.Range("Z1").CurrentRegion

            tempRange.Rows(1).Delete
            tempRange.Rows(tempRange.Rows.Count).Delete
            tempRange.Columns(tempRange.Columns.Count).Delete

            Set dataRange = ws.Range("Z1").CurrentRegion

            dataRange.Cells(1, 1).Value = vbNullString
            Remove_Zero_Category_Rows dataRange
            Set dataRange = ws.Range("Z1").CurrentRegion

            On Error Resume Next
            ws.ChartObjects("QC_Chart").Delete
            On Error GoTo 0

            Set chObj = ws.ChartObjects.Add( _
                Left:=ws.Range("E95").Left, _
                Top:=ws.Range("E95").Top, _
                Width:=850, _
                Height:=420)

            chObj.Name = "QC_Chart"

            With chObj.Chart
                .chartType = xlColumnStacked
                .SetSourceData Source:=dataRange
                .PlotBy = xlColumns

                .HasTitle = True
                .ChartTitle.Text = "Failure Modes"

                .HasLegend = True
                .Legend.Position = xlLegendPositionBottom

                .Axes(xlCategory).TickLabels.Orientation = 45

                For Each s In .SeriesCollection
                    s.HasDataLabels = True
                    s.DataLabels.ShowValue = True
                Next s
                Remove_Zero_DataLabels chObj.Chart
            End With

        End If
    Next ws

    ' 2) Global max from Pivot in A1:B14
    yMaxGlobal = GetGlobalMaxFromPivotCount(wb, "A1:B14")

    ' 3) Apply unified Y max
    ApplyYAxisMaxToAllQCCharts wb, yMaxGlobal

End Sub

' =========================================================
' Find PivotTable that intersects a given address range
' =========================================================
Private Function GetPivotInRange(ByVal ws As Worksheet, ByVal addr As String) As PivotTable
    Dim pt As PivotTable
    For Each pt In ws.PivotTables
        If Not Intersect(pt.TableRange2, ws.Range(addr)) Is Nothing Then
            Set GetPivotInRange = pt
            Exit Function
        End If
    Next pt
    Set GetPivotInRange = Nothing
End Function

' =========================================================
' Compute global max from all sheets (Pivot in A1:B14, exclude Grand Total)
' Rounded up to nearest 10
' =========================================================
Private Function GetGlobalMaxFromPivotCount(ByVal wb As Workbook, ByVal pivotArea As String) As Double

    Dim ws As Worksheet
    Dim targetPivot As PivotTable
    Dim globalMax As Double
    Dim localVal As Double
    Dim r As Long
    Dim lastRow As Long

    globalMax = 0

    For Each ws In wb.Worksheets

        Set targetPivot = GetPivotInRange(ws, pivotArea)

        If Not targetPivot Is Nothing Then

            lastRow = targetPivot.TableRange2.Rows.Count

            ' Data rows: 4 .. lastRow-1 (exclude Grand Total row)
            For r = 4 To lastRow - 1
                localVal = ws.Cells(r, 2).Value
                If localVal > globalMax Then globalMax = localVal
            Next r

        End If

    Next ws

    If globalMax <= 0 Then
        GetGlobalMaxFromPivotCount = 10
    Else
        GetGlobalMaxFromPivotCount = Application.WorksheetFunction.Ceiling(globalMax, 10)
    End If

End Function

Private Sub ApplyYAxisMaxToAllQCCharts(ByVal wb As Workbook, ByVal yMax As Double)

    Dim ws As Worksheet
    Dim chObj As ChartObject

    For Each ws In wb.Worksheets
        For Each chObj In ws.ChartObjects
            If chObj.Chart.HasAxis(xlValue) Then
                chObj.Chart.Axes(xlValue).MaximumScale = yMax
            End If
        Next chObj
    Next ws

End Sub

' =========================================================
' Remove ALL data labels whose value = 0 (keep only real numbers)
' =========================================================
Private Sub Remove_Zero_DataLabels(ByVal ch As Chart)

    Dim s As Series
    Dim i As Long
    Dim v As Variant

    On Error Resume Next

    For Each s In ch.SeriesCollection

        v = s.Values

        For i = 1 To s.Points.Count
            If IsArray(v) Then
                If CDbl(v(i)) = 0 Then
                    s.Points(i).HasDataLabel = False
                Else
                    s.Points(i).HasDataLabel = True
                    s.Points(i).DataLabel.ShowValue = True
                End If
            Else
                If CDbl(v) = 0 Then
                    s.Points(i).HasDataLabel = False
                Else
                    s.Points(i).HasDataLabel = True
                    s.Points(i).DataLabel.ShowValue = True
                End If
            End If
        Next i

    Next s

    On Error GoTo 0
End Sub

' =========================================================
' Remove category rows where all values are 0 (hide from chart)
' Safe deletion: delete ONLY inside the temp table range
' =========================================================
Private Sub Remove_Zero_Category_Rows(ByRef rngTable As Range)

    Dim ws As Worksheet
    Dim r As Long
    Dim rowSum As Double
    Dim lastCol As Long
    Dim startRow As Long, endRow As Long
    Dim startCol As Long, endCol As Long

    If rngTable Is Nothing Then Exit Sub
    If rngTable.Rows.Count < 2 Then Exit Sub

    Set ws = rngTable.Worksheet

    startRow = rngTable.Row
    startCol = rngTable.Column
    endRow = startRow + rngTable.Rows.Count - 1
    endCol = startCol + rngTable.Columns.Count - 1
    lastCol = rngTable.Columns.Count

    For r = endRow To startRow + 1 Step -1

        rowSum = Application.WorksheetFunction.Sum( _
                    ws.Range(ws.Cells(r, startCol + 1), ws.Cells(r, endCol)))

        If rowSum = 0 Then
            ws.Range(ws.Cells(r, startCol), ws.Cells(r, endCol)).Delete Shift:=xlShiftUp
        End If

    Next r

End Sub
