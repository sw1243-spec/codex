Attribute VB_Name = "LpaScheduler"
Option Explicit

Public Sub BuildMonthlyFiles_CurrentState_ToDec_Soft()
    On Error GoTo EH

    Const TITLE_ROW As Long = 2
    Const TITLE_COL As Long = 6
    Const DAY_ROW As Long = 3
    Const WEEKDAY_ROW As Long = 5
    Const START_COL As Long = 6
    Const MAX_DAY_COL As Long = 36
    Const DATA_ROW_START As Long = 6

    Dim templatePath As String, outputFolder As String
    Dim outPath As String, outName As String
    Dim sourceMonth As Long, sourceYear As Long
    Dim targetMonth As Long, lastRow As Long

    Dim wbTemplate As Workbook, wbOut As Workbook, wbState As Workbook
    Dim wsTemplate As Worksheet, wsOut As Worksheet, wsPrev As Worksheet
    Dim rowsL3Final As Variant

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    templatePath = PickTemplateWorkbookPath_Soft()
    If Len(templatePath) = 0 Then GoTo SAFE_EXIT

    outputFolder = PickOutputFolderPath_Soft()
    If Len(outputFolder) = 0 Then GoTo SAFE_EXIT

    Set wbTemplate = Workbooks.Open(templatePath, ReadOnly:=True)
    Set wsTemplate = wbTemplate.Worksheets(1)

    If Not ExtractMonthYearFromTitle(wsTemplate, sourceMonth, sourceYear) Then
        Err.Raise vbObjectError + 5001, , "Could not parse month/year from title."
    End If

    If sourceMonth >= 12 Then
        MsgBox "Source month is December. Nothing to generate.", vbInformation
        GoTo SAFE_EXIT
    End If

    Set wbState = Workbooks.Add(xlWBATWorksheet)
    wbState.Worksheets(1).Name = "TMP_DELETE"

    wsTemplate.Copy After:=wbState.Worksheets(wbState.Worksheets.Count)
    Set wsPrev = wbState.Worksheets(wbState.Worksheets.Count)
    wsPrev.Name = "STATE_" & Format$(sourceMonth, "00")

    For targetMonth = sourceMonth + 1 To 12
        outName = BuildOutputNameFromTemplate_Soft(GetFileNameOnly_Soft(templatePath), sourceYear, sourceMonth, targetMonth)
        outPath = EnsureTrailingSlash_Soft(outputFolder) & outName

        If Dir(outPath) <> "" Then Kill outPath
        FileCopy templatePath, outPath

        Set wbOut = Workbooks.Open(outPath)
        Set wsOut = wbOut.Worksheets(1)
        lastRow = wsOut.Cells(wsOut.rows.Count, 4).End(xlUp).Row

        UpdateTitleAndCalendar wsOut, sourceYear, targetMonth, TITLE_ROW, TITLE_COL, DAY_ROW, WEEKDAY_ROW, START_COL, MAX_DAY_COL
        RepaintDayAreaByWeekdayType wsTemplate, wsOut, WEEKDAY_ROW, DAY_ROW, DATA_ROW_START, START_COL, MAX_DAY_COL, lastRow

        ApplyLevel4Monthly wsPrev, wsTemplate, wsOut, sourceYear, targetMonth, DAY_ROW, START_COL, MAX_DAY_COL, lastRow
        ApplyLevel3BiWeekly_Current wsPrev, wsTemplate, wsOut, sourceYear, targetMonth, DAY_ROW, WEEKDAY_ROW, START_COL, MAX_DAY_COL, DATA_ROW_START, lastRow
        ApplyLevel2Weekly_Current wsPrev, wsTemplate, wsOut, sourceYear, targetMonth, DAY_ROW, WEEKDAY_ROW, START_COL, MAX_DAY_COL, DATA_ROW_START, lastRow
        ApplyLevel1_Current wsPrev, wsTemplate, wsOut, DAY_ROW, WEEKDAY_ROW, START_COL, MAX_DAY_COL, DATA_ROW_START, lastRow

        rowsL3Final = GetRowsByLevelFrequency(wsOut, 3, "BIWEEKLY", 5, DATA_ROW_START, lastRow)
        CleanupLevel3BlankToWhite wsOut, rowsL3Final, DAY_ROW, WEEKDAY_ROW, START_COL, MAX_DAY_COL

        ForceWeekendEmpty wsOut, WEEKDAY_ROW, START_COL, MAX_DAY_COL, DATA_ROW_START, lastRow
        PaintBlankWeekdayWhite wsOut, DAY_ROW, WEEKDAY_ROW, START_COL, MAX_DAY_COL, DATA_ROW_START, lastRow

        ' Preserve the generated month as the next iteration state.
        wsOut.Copy After:=wbState.Worksheets(wbState.Worksheets.Count)
        Set wsPrev = wbState.Worksheets(wbState.Worksheets.Count)
        wsPrev.Name = "STATE_" & Format$(targetMonth, "00")

        '

        DeleteTrailingDayColumns wsOut, sourceYear, targetMonth, START_COL, MAX_DAY_COL

        wbOut.Save
        wbOut.Close SaveChanges:=True
        Set wbOut = Nothing

    Next targetMonth

    MsgBox "Done: generated files to December.", vbInformation

SAFE_EXIT:
    On Error Resume Next
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    If Not wbState Is Nothing Then wbState.Close SaveChanges:=False
    If Not wbTemplate Is Nothing Then wbTemplate.Close SaveChanges:=False

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    Resume SAFE_EXIT
End Sub

Private Function PickTemplateWorkbookPath_Soft() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = "Select template workbook"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xlsx;*.xlsm;*.xls"
        If .Show <> -1 Then Exit Function
        PickTemplateWorkbookPath_Soft = .SelectedItems(1)
    End With
End Function

Private Function PickOutputFolderPath_Soft() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    With fd
        .Title = "Select output folder"
        If .Show <> -1 Then Exit Function
        PickOutputFolderPath_Soft = .SelectedItems(1)
    End With
End Function

Private Function GetFileNameOnly_Soft(ByVal fullPath As String) As String
    GetFileNameOnly_Soft = Mid$(fullPath, InStrRev(fullPath, "\") + 1)
End Function

Private Function EnsureTrailingSlash_Soft(ByVal folderPath As String) As String
    If Right$(folderPath, 1) = "\" Then
        EnsureTrailingSlash_Soft = folderPath
    Else
        EnsureTrailingSlash_Soft = folderPath & "\"
    End If
End Function


Private Function BuildOutputNameFromTemplate_Soft(ByVal sourceFileName As String, _
                                                  ByVal y As Long, _
                                                  ByVal sourceMonth As Long, _
                                                  ByVal targetMonth As Long) As String
    Dim dotPos As Long
    Dim noExt As String, extPart As String
    Dim prefix As String, tailDate As String
    Dim baseRev As Long, outRev As Long
    Dim outDay As Long

    dotPos = InStrRev(sourceFileName, ".")
    If dotPos > 1 Then
        noExt = Left$(sourceFileName, dotPos - 1)
        extPart = Mid$(sourceFileName, dotPos)
    Else
        noExt = sourceFileName
        extPart = ".xlsx"
    End If

    ' 1) Revision update
    ' Rule applied to match your example:
    ' - Base increment by month gap
    ' - Plus extra +1 for each month where day 1 is weekend (between source+1 and target)
    baseRev = ExtractLastParenNumber(noExt)
    If baseRev >= 0 Then
        outRev = baseRev + (targetMonth - sourceMonth) + CountWeekendStartMonths(y, sourceMonth + 1, targetMonth)
        noExt = ReplaceLastParenNumber(noExt, outRev)
    End If

    ' 2) Keep original prefix before trailing date
    If Len(noExt) >= 10 Then
        tailDate = Right$(noExt, 10)
        If tailDate Like "##.##.####" Then
            prefix = Left$(noExt, Len(noExt) - 10)
        Else
            prefix = noExt & "_"
        End If
    Else
        prefix = noExt & "_"
    End If

    ' 3) Date part = target month + first business day
    outDay = FirstBusinessDayOfMonth(y, targetMonth)

    BuildOutputNameFromTemplate_Soft = prefix & _
                                       Format$(targetMonth, "00") & "." & _
                                       Format$(outDay, "00") & "." & _
                                       CStr(y) & extPart
End Function


Private Function ExtractMonthYearFromTitle(ByVal ws As Worksheet, ByRef m As Long, ByRef y As Long) As Boolean
    Dim t As String, p As Long, my As String, dt As Date
    On Error GoTo FAIL

    t = CStr(ws.Cells(2, 6).MergeArea.Cells(1, 1).Value)
    p = InStrRev(t, "-")
    If p = 0 Then GoTo FAIL

    my = Trim$(Mid$(t, p + 1))
    dt = DateValue("1 " & my)

    m = Month(dt)
    y = Year(dt)
    ExtractMonthYearFromTitle = True
    Exit Function

FAIL:
    ExtractMonthYearFromTitle = False
    m = 0
    y = 0
End Function

Private Sub UpdateTitleAndCalendar(ByVal ws As Worksheet, ByVal y As Long, ByVal m As Long, _
                                   ByVal titleRow As Long, ByVal titleCol As Long, _
                                   ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                   ByVal cStart As Long, ByVal cEnd As Long)
    Dim daysInMonth As Long, c As Long, d As Long

    daysInMonth = Day(dateSerial(y, m + 1, 0))
    SetCellSafe ws.Cells(titleRow, titleCol), "LPA SCHEDULE-  " & MonthName(m, False) & " " & y

    d = 1
    For c = cStart To cEnd
        If d <= daysInMonth Then
            SetCellSafe ws.Cells(dayRow, c), CStr(d)
            SetCellSafe ws.Cells(weekdayRow, c), Format$(dateSerial(y, m, d), "ddd")
            d = d + 1
        Else
            ClearCellSafe ws.Cells(dayRow, c)
            ClearCellSafe ws.Cells(weekdayRow, c)
        End If
    Next c
End Sub

Private Sub RepaintDayAreaByWeekdayType(ByVal wsSrc As Worksheet, ByVal wsOut As Worksheet, _
                                        ByVal weekdayRow As Long, ByVal dayRow As Long, _
                                        ByVal dataRowStart As Long, ByVal cStart As Long, ByVal cEnd As Long, _
                                        ByVal lastRow As Long)
    Dim weekdayMap As Object
    Dim c As Long, r As Long
    Dim lbl As String, srcStyleCol As Long

    Set weekdayMap = CreateObject("Scripting.Dictionary")

    For c = cStart To cEnd
        lbl = Trim$(CStr(wsSrc.Cells(weekdayRow, c).Text))
        If Len(lbl) > 0 Then
            If Not weekdayMap.Exists(lbl) Then weekdayMap.Add lbl, c
        End If
    Next c

    For c = cStart To cEnd
        If Trim$(CStr(wsOut.Cells(dayRow, c).Text)) <> "" Then
            lbl = Trim$(CStr(wsOut.Cells(weekdayRow, c).Text))
            If weekdayMap.Exists(lbl) Then
                srcStyleCol = CLng(weekdayMap(lbl))
                wsSrc.Range(wsSrc.Cells(dataRowStart, srcStyleCol), wsSrc.Cells(lastRow, srcStyleCol)).Copy _
                    Destination:=wsOut.Range(wsOut.Cells(dataRowStart, c), wsOut.Cells(lastRow, c))
            End If

            For r = dataRowStart To lastRow
                ClearCellSafe wsOut.Cells(r, c)
            Next r
        End If
    Next c
End Sub

Private Sub ApplyLevel4Monthly(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                               ByVal targetYear As Long, ByVal targetMonth As Long, _
                               ByVal dayRow As Long, ByVal cStart As Long, ByVal cEnd As Long, _
                               ByVal lastRow As Long)
    Dim rowL4 As Long, srcColL4 As Long, dstColL4 As Long
    Dim srcTask As String, nextTask As String
    Dim c As Long, lastBiz As Long
    Dim sampleCell As Range

    rowL4 = FindFirstRowByLevelFrequency(wsOut, 4, "MONTHLY", 6, lastRow)
    If rowL4 = 0 Then Exit Sub

    srcColL4 = FindFirstTaskCol(wsPrev, rowL4, dayRow, cStart, cEnd)
    If srcColL4 = 0 Then Exit Sub

    srcTask = Trim$(CStr(wsPrev.Cells(rowL4, srcColL4).Value))
    nextTask = NextLevelTask(srcTask)

    For c = cStart To cEnd
        If Trim$(CStr(wsOut.Cells(dayRow, c).Text)) <> "" Then
            ClearCellSafe wsOut.Cells(rowL4, c)
        End If
    Next c

    lastBiz = LastBusinessDay(targetYear, targetMonth)
    dstColL4 = ColByDay(wsOut, dayRow, cStart, cEnd, lastBiz)
    If dstColL4 = 0 Then Exit Sub

    Set sampleCell = FindBestSampleForValue(wsTemplate, rowL4, nextTask, cStart, cEnd)
    PutValueWithFormat wsOut, rowL4, dstColL4, nextTask, sampleCell
End Sub

Private Sub ApplyLevel3BiWeekly_Current(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                        ByVal targetYear As Long, ByVal targetMonth As Long, _
                                        ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                        ByVal cStart As Long, ByVal cEnd As Long, _
                                        ByVal dataRowStart As Long, ByVal lastRow As Long)
    Dim rowsL3 As Variant
    Dim r1 As Long, r2 As Long, r3 As Long, r4 As Long, r5 As Long
    Dim c As Long
    Dim cMon2 As Long, cTue2 As Long, cWed2 As Long, cThu2 As Long
    Dim cMon3 As Long, cTue3 As Long, cWed3 As Long, cThu3 As Long
    Dim startTok As String, t2 As String, t3 As String, t4 As String, t5 As String
    Dim lineSample As Range, logiSample As Range, maintSample As Range
    Dim prevCol As Long
    Dim prevYear As Long, prevMonth As Long

    rowsL3 = GetRowsByLevelFrequency(wsOut, 3, "BIWEEKLY", 5, dataRowStart, lastRow)
    r1 = CLng(rowsL3(1)): r2 = CLng(rowsL3(2)): r3 = CLng(rowsL3(3)): r4 = CLng(rowsL3(4)): r5 = CLng(rowsL3(5))
    If r1 = 0 Or r2 = 0 Or r3 = 0 Or r4 = 0 Or r5 = 0 Then Exit Sub

    For c = cStart To cEnd
        If Trim$(CStr(wsOut.Cells(dayRow, c).Text)) <> "" Then
            ClearCellSafe wsOut.Cells(r1, c)
            ClearCellSafe wsOut.Cells(r2, c)
            ClearCellSafe wsOut.Cells(r3, c)
            ClearCellSafe wsOut.Cells(r4, c)
            ClearCellSafe wsOut.Cells(r5, c)
        End If
    Next c

    GetPrevMonthYear targetYear, targetMonth, prevYear, prevMonth
    prevCol = ColByCalendarWeekAndWeekday(wsPrev, prevYear, prevMonth, 2, "Mon", dayRow, weekdayRow, cStart, cEnd)

    If prevCol > 0 Then startTok = NormalizeLineToken(CStr(wsPrev.Cells(r1, prevCol).Value))
    If startTok = "" Then startTok = NormalizeLineToken(FindFirstTaskTextInRow(wsPrev, r1, cStart, cEnd))
    If startTok = "" Then startTok = "3/4"
    startTok = NextLineToken(startTok)
    If startTok = "" Then startTok = "A/B"

    t2 = NextLineToken(startTok)
    t3 = NextLineToken(t2)
    t4 = NextLineToken(t3)
    t5 = NextLineToken(t4)

    Set lineSample = FindBestSampleForValue(wsTemplate, r1, "Line #" & startTok, cStart, cEnd)
    Set logiSample = FindBestSampleForValue(wsTemplate, r2, "Logistic", cStart, cEnd)
    Set maintSample = FindBestSampleForValue(wsTemplate, r4, "Maintenance", cStart, cEnd)

    cMon2 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 2, "Mon", dayRow, weekdayRow, cStart, cEnd)
    cTue2 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 2, "Tue", dayRow, weekdayRow, cStart, cEnd)
    cWed2 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 2, "Wed", dayRow, weekdayRow, cStart, cEnd)
    cThu2 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 2, "Thu", dayRow, weekdayRow, cStart, cEnd)

    cMon3 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 3, "Mon", dayRow, weekdayRow, cStart, cEnd)
    cTue3 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 3, "Tue", dayRow, weekdayRow, cStart, cEnd)
    cWed3 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 3, "Wed", dayRow, weekdayRow, cStart, cEnd)
    cThu3 = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, 3, "Thu", dayRow, weekdayRow, cStart, cEnd)

    PutValueWithFormat wsOut, r1, cMon2, "Line #" & startTok, lineSample
    PutValueWithFormat wsOut, r2, cTue2, "Line #" & t2, lineSample
    PutValueWithFormat wsOut, r3, cWed2, "Line #" & t3, lineSample
    PutValueWithFormat wsOut, r4, cThu2, "Maintenance", maintSample
    PutValueWithFormat wsOut, r5, cTue2, "Line #" & PrevLineToken(startTok), lineSample

    PutValueWithFormat wsOut, r1, cMon3, "Line #" & t2, lineSample
    PutValueWithFormat wsOut, r2, cTue3, "Logistic", logiSample
    PutValueWithFormat wsOut, r3, cWed3, "Line #" & t4, lineSample
    PutValueWithFormat wsOut, r4, cThu3, "Line #" & t5, lineSample
    PutValueWithFormat wsOut, r5, cTue3, "Line #" & startTok, lineSample
End Sub

Private Sub ApplyLevel2Weekly_Current(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                      ByVal targetYear As Long, ByVal targetMonth As Long, _
                                      ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                      ByVal cStart As Long, ByVal cEnd As Long, _
                                      ByVal dataRowStart As Long, ByVal lastRow As Long)
    Dim rowsL2 As Variant
    Dim r As Long, i As Long, c As Long
    Dim row6 As Long
    Dim week1Workdays As Long, wkLogi As Long, wkMaint As Long
    Dim cFriLogi As Long, cFriMaint As Long, cFri As Long
    Dim sampleLogi6 As Range, sampleMaint6 As Range
    Dim w As Long

    rowsL2 = GetRowsByLevelFrequency(wsOut, 2, "WEEKLY", 6, dataRowStart, lastRow)

    For i = 1 To 6
        r = CLng(rowsL2(i))
        If r > 0 Then
            For c = cStart To cEnd
                If Trim$(CStr(wsOut.Cells(dayRow, c).Text)) <> "" Then
                    ClearCellSafe wsOut.Cells(r, c)
                End If
            Next c
        End If
    Next i

    row6 = CLng(rowsL2(6))

    week1Workdays = CountWeekWorkdays(wsOut, targetYear, targetMonth, 1, dayRow, cStart, cEnd)
    If week1Workdays < 5 Then
        wkLogi = 2
        wkMaint = 4
    Else
        wkLogi = 1
        wkMaint = 3
    End If

    ApplyLevel2Rows1To5_Seeded wsPrev, wsTemplate, wsOut, targetYear, targetMonth, rowsL2, dayRow, cStart, cEnd, row6, wkLogi, wkMaint

    If row6 > 0 Then
        Set sampleLogi6 = FindBestSampleForValue(wsTemplate, row6, "Logistic", cStart, cEnd)
        Set sampleMaint6 = FindBestSampleForValue(wsTemplate, row6, "Maintenance", cStart, cEnd)

        For w = 1 To 6
            cFri = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, w, "Fri", dayRow, weekdayRow, cStart, cEnd)
            If cFri > 0 Then
                ClearCellSafe wsOut.Cells(row6, cFri)
                RestoreCellFormatFromTemplateByWeekday wsTemplate, wsOut, row6, cFri, dayRow, weekdayRow, cStart, cEnd
            End If
        Next w

        cFriLogi = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, wkLogi, "Fri", dayRow, weekdayRow, cStart, cEnd)
        cFriMaint = ColByCalendarWeekAndWeekday(wsOut, targetYear, targetMonth, wkMaint, "Fri", dayRow, weekdayRow, cStart, cEnd)

        PutValueWithFormat wsOut, row6, cFriLogi, "Logistic", sampleLogi6
        PutValueWithFormat wsOut, row6, cFriMaint, "Maintenance", sampleMaint6
    End If

    CleanupLevel2BlankCells wsTemplate, wsOut, rowsL2, dayRow, weekdayRow, cStart, cEnd
End Sub


Private Sub ApplyLevel2Rows1To5_Seeded(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                       ByVal targetYear As Long, ByVal targetMonth As Long, _
                                       ByVal rowsL2 As Variant, _
                                       ByVal dayRow As Long, ByVal cStart As Long, ByVal cEnd As Long, _
                                       ByVal row6 As Long, ByVal wkLogi As Long, ByVal wkMaint As Long)
    Dim tok As String
    Dim sampleLine As Range
    Dim c As Long, d As Long, wd As Long
    Dim r As Long, rowIdx As Long
    Dim weekNo As Long

    tok = GetLevel2SeedTokenFromPrev(wsPrev, CLng(rowsL2(1)), targetYear, targetMonth, dayRow, cStart, cEnd)
    If tok = "" Then tok = "C"

    Set sampleLine = FindBestSampleForValue(wsTemplate, CLng(rowsL2(1)), "Line #1/2", cStart, cEnd)

    rowIdx = 1

    For c = cStart To cEnd
        If IsNumeric(wsOut.Cells(dayRow, c).Value) Then
            d = CLng(wsOut.Cells(dayRow, c).Value)
            wd = Weekday(dateSerial(targetYear, targetMonth, d), vbMonday) '1=Mon ... 5=Fri

            If wd <= 5 Then
                If rowIdx <= 5 Then
                    r = CLng(rowsL2(rowIdx))
                    If r > 0 Then
                        PutValueWithFormat wsOut, r, c, "Line #" & tok, sampleLine
                        tok = NextLineToken(tok)
                        If tok = "" Then tok = "1/2"
                    End If
                    rowIdx = rowIdx + 1
                End If

                If wd = 5 Then
                    weekNo = CalendarWeekOfMonth(targetYear, targetMonth, d)
                    rowIdx = 1

                    '
                    If row6 > 0 Then
                        If weekNo = wkLogi Or weekNo = wkMaint Then
                            tok = NextLineToken(tok)
                            If tok = "" Then tok = "1/2"
                        End If
                    End If
                End If
            End If
        End If
    Next c
End Sub





Private Function GetLevel2SeedTokenFromPrev(ByVal wsPrev As Worksheet, ByVal topRow As Long, _
                                            ByVal targetYear As Long, ByVal targetMonth As Long, _
                                            ByVal dayRow As Long, ByVal cStart As Long, ByVal cEnd As Long) As String
    Dim prevYear As Long, prevMonth As Long
    Dim c As Long, d As Long, wd As Long
    Dim tok As String

    GetPrevMonthYear targetYear, targetMonth, prevYear, prevMonth

    tok = ""
    For c = cStart To cEnd
        If IsNumeric(wsPrev.Cells(dayRow, c).Value) Then
            d = CLng(wsPrev.Cells(dayRow, c).Value)
            If CalendarWeekOfMonth(prevYear, prevMonth, d) = 1 Then
                wd = Weekday(dateSerial(prevYear, prevMonth, d), vbMonday)
                If wd <= 5 Then
                    tok = NormalizeLineToken(CStr(wsPrev.Cells(topRow, c).Value))
                    If tok <> "" Then Exit For
                End If
            End If
        End If
    Next c

    If tok = "" Then tok = NormalizeLineToken(FindFirstTaskTextInRow(wsPrev, topRow, cStart, cEnd))

    If tok = "" Then
        GetLevel2SeedTokenFromPrev = "C"
    Else
        GetLevel2SeedTokenFromPrev = NextLineToken(tok)
        If GetLevel2SeedTokenFromPrev = "" Then GetLevel2SeedTokenFromPrev = "C"
    End If
End Function

Private Function CountWeekWorkdays(ByVal ws As Worksheet, ByVal y As Long, ByVal m As Long, ByVal targetWeek As Long, _
                                   ByVal dayRow As Long, ByVal cStart As Long, ByVal cEnd As Long) As Long
    Dim c As Long, d As Long, wd As Long
    Dim cnt As Long

    cnt = 0
    For c = cStart To cEnd
        If IsNumeric(ws.Cells(dayRow, c).Value) Then
            d = CLng(ws.Cells(dayRow, c).Value)
            If CalendarWeekOfMonth(y, m, d) = targetWeek Then
                wd = Weekday(dateSerial(y, m, d), vbMonday)
                If wd <= 5 Then cnt = cnt + 1
            End If
        End If
    Next c

    CountWeekWorkdays = cnt
End Function

Private Sub CleanupLevel2BlankCells(ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, ByVal rowsL2 As Variant, _
                                    ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                    ByVal cStart As Long, ByVal cEnd As Long)
    Dim i As Long, r As Long, c As Long

    For i = 1 To 6
        r = CLng(rowsL2(i))
        If r > 0 Then
            For c = cStart To cEnd
                If IsNumeric(wsOut.Cells(dayRow, c).Value) Then
                    If IsTaskCellEmpty(wsOut.Cells(r, c)) Then
                        RestoreCellFormatFromTemplateByWeekday wsTemplate, wsOut, r, c, dayRow, weekdayRow, cStart, cEnd
                    End If
                End If
            Next c
        End If
    Next i
End Sub

Private Sub RestoreCellFormatFromTemplateByWeekday(ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                                   ByVal rowNum As Long, ByVal targetCol As Long, _
                                                   ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                                   ByVal cStart As Long, ByVal cEnd As Long)
    Dim wd As String, srcCol As Long

    wd = Trim$(CStr(wsOut.Cells(weekdayRow, targetCol).Text))
    srcCol = FindFirstTemplateColByWeekday(wsTemplate, weekdayRow, dayRow, cStart, cEnd, wd)

    If srcCol > 0 Then
        wsTemplate.Cells(rowNum, srcCol).Copy
        wsOut.Cells(rowNum, targetCol).PasteSpecial xlPasteFormats
        Application.CutCopyMode = False
    End If
End Sub

Private Function FindFirstTemplateColByWeekday(ByVal ws As Worksheet, ByVal weekdayRow As Long, ByVal dayRow As Long, _
                                               ByVal cStart As Long, ByVal cEnd As Long, ByVal wd As String) As Long
    Dim c As Long
    For c = cStart To cEnd
        If IsNumeric(ws.Cells(dayRow, c).Value) Then
            If UCase$(Trim$(CStr(ws.Cells(weekdayRow, c).Text))) = UCase$(wd) Then
                FindFirstTemplateColByWeekday = c
                Exit Function
            End If
        End If
    Next c
    FindFirstTemplateColByWeekday = 0
End Function

Private Sub ApplyLevel1_Current(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                ByVal cStart As Long, ByVal cEnd As Long, _
                                ByVal dataRowStart As Long, ByVal lastRow As Long)
    Dim rowsL1 As Variant
    Dim i As Long, r As Long, c As Long

    rowsL1 = GetRowsByLevelFrequency(wsOut, 1, "TWICEWEEK", 12, dataRowStart, lastRow)

    For i = 1 To 12
        r = CLng(rowsL1(i))
        If r > 0 Then
            For c = cStart To cEnd
                If Trim$(CStr(wsOut.Cells(dayRow, c).Text)) <> "" Then
                    ClearCellSafe wsOut.Cells(r, c)
                End If
            Next c
        End If
    Next i

    For i = 1 To 12
        r = CLng(rowsL1(i))
        If r <= 0 Then GoTo CONTINUE_I

        If r = 23 Then
            ApplyLevel1Row23Special wsPrev, wsTemplate, wsOut, r, dayRow, weekdayRow, cStart, cEnd
        ElseIf r = 24 Then
            ApplyLevel1Row19Exception wsPrev, wsTemplate, wsOut, r, dayRow, weekdayRow, cStart, cEnd
        Else
            ApplyLevel1StandardRow wsPrev, wsTemplate, wsOut, r, dayRow, weekdayRow, cStart, cEnd
        End If

CONTINUE_I:
    Next i
End Sub

Private Sub ApplyLevel1StandardRow(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                   ByVal rowNum As Long, ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                   ByVal cStart As Long, ByVal cEnd As Long)
    Dim wd1 As String, wd2 As String, wd As String
    Dim tok1 As String, tok2 As String, tokDef As String
    Dim c As Long
    Dim sampleLine As Range

    GetTwoWeekdaysFromPrev wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd, wd1, wd2
    If wd1 = "" Then Exit Sub

    tokDef = L1DefaultStartToken(wsPrev, rowNum, cStart, cEnd)

    tok1 = L1StartTokenByWeekdayFromPrev(wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd, wd1)
    If tok1 = "" Then tok1 = tokDef

    tok2 = L1StartTokenByWeekdayFromPrev(wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd, wd2)
    If tok2 = "" Then tok2 = tokDef

    Set sampleLine = FindBestSampleForValue(wsTemplate, rowNum, "Line #1/2", cStart, cEnd)

    For c = cStart To cEnd
        If IsNumeric(wsOut.Cells(dayRow, c).Value) Then
            wd = Trim$(CStr(wsOut.Cells(weekdayRow, c).Text))

            If wd = wd1 Then
                PutValueWithFormat wsOut, rowNum, c, "Line #" & tok1, sampleLine
                tok1 = NextLineToken(tok1)
                If tok1 = "" Then tok1 = "1/2"

            ElseIf wd = wd2 Then
                PutValueWithFormat wsOut, rowNum, c, "Line #" & tok2, sampleLine
                tok2 = NextLineToken(tok2)
                If tok2 = "" Then tok2 = "1/2"
            End If
        End If
    Next c
End Sub


Private Sub ApplyLevel1Row23Special(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                    ByVal rowNum As Long, ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                    ByVal cStart As Long, ByVal cEnd As Long)
    Dim occ As Long
    Dim cTue As Long, cThu As Long, cFri As Long
    Dim tok As String
    Dim sampleMaint As Range, sampleLogi As Range, sampleLine As Range

    Set sampleMaint = FindBestSampleForValue(wsTemplate, rowNum, "Maintenance", cStart, cEnd)
    Set sampleLogi = FindBestSampleForValue(wsTemplate, rowNum, "Logistic", cStart, cEnd)
    Set sampleLine = FindBestSampleForValue(wsTemplate, rowNum, "Line #1/2", cStart, cEnd)

    tok = GetRow23TuesdayStartToken(wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd)
    If tok = "" Then tok = "1/2"

    For occ = 1 To 5
        cTue = ColByWeekdayOccurrence(wsOut, dayRow, weekdayRow, cStart, cEnd, "Tue", occ)
        If cTue > 0 Then
            PutValueWithFormat wsOut, rowNum, cTue, "Line #" & tok, sampleLine
            tok = NextLineToken(tok)
            If tok = "" Then tok = "1/2"
        End If

        cThu = ColByWeekdayOccurrence(wsOut, dayRow, weekdayRow, cStart, cEnd, "Thu", occ)
        If cThu > 0 Then
            If (occ Mod 2) = 1 Then
                PutValueWithFormat wsOut, rowNum, cThu, "Maintenance", sampleMaint
            Else
                PutValueWithFormat wsOut, rowNum, cThu, "Logistic", sampleLogi
            End If
        End If

        cFri = ColByWeekdayOccurrence(wsOut, dayRow, weekdayRow, cStart, cEnd, "Fri", occ)
        If cFri > 0 Then
            ClearCellSafe wsOut.Cells(rowNum, cFri)
            wsOut.Cells(rowNum, cFri).Interior.Pattern = xlNone
        End If
    Next occ
End Sub

Private Sub ApplyLevel1Row19Exception(ByVal wsPrev As Worksheet, ByVal wsTemplate As Worksheet, ByVal wsOut As Worksheet, _
                                      ByVal rowNum As Long, ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                      ByVal cStart As Long, ByVal cEnd As Long)
    Dim tokTue As String, tokWed As String, tokThu As String, tokDef As String
    Dim occ As Long, cA As Long, cB As Long, c As Long
    Dim sampleLine As Range
    Dim wd As String

    tokDef = L1DefaultStartToken(wsPrev, rowNum, cStart, cEnd)

    tokTue = L1StartTokenByWeekdayFromPrev(wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd, "Tue")
    tokWed = L1StartTokenByWeekdayFromPrev(wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd, "Wed")
    tokThu = L1StartTokenByWeekdayFromPrev(wsPrev, rowNum, dayRow, weekdayRow, cStart, cEnd, "Thu")

    If tokTue = "" Then tokTue = tokDef
    If tokWed = "" Then tokWed = tokDef
    If tokThu = "" Then tokThu = tokDef

    Set sampleLine = FindBestSampleForValue(wsTemplate, rowNum, "Line #1/2", cStart, cEnd)

    For occ = 1 To 5
        If occ = 1 Then
            cA = ColByWeekdayOccurrence(wsOut, dayRow, weekdayRow, cStart, cEnd, "Wed", 1)
            If cA > 0 Then
                PutValueWithFormat wsOut, rowNum, cA, "Line #" & tokWed, sampleLine
                tokWed = NextLineToken(tokWed)
                If tokWed = "" Then tokWed = "1/2"
            End If
        Else
            cA = ColByWeekdayOccurrence(wsOut, dayRow, weekdayRow, cStart, cEnd, "Tue", occ)
            If cA > 0 Then
                PutValueWithFormat wsOut, rowNum, cA, "Line #" & tokTue, sampleLine
                tokTue = NextLineToken(tokTue)
                If tokTue = "" Then tokTue = "1/2"
            End If
        End If

        cB = ColByWeekdayOccurrence(wsOut, dayRow, weekdayRow, cStart, cEnd, "Thu", occ)
        If cB > 0 Then
            PutValueWithFormat wsOut, rowNum, cB, "Line #" & tokThu, sampleLine
            tokThu = NextLineToken(tokThu)
            If tokThu = "" Then tokThu = "1/2"
        End If
    Next occ

    For c = cStart To cEnd
        If IsNumeric(wsOut.Cells(dayRow, c).Value) Then
            wd = Trim$(CStr(wsOut.Cells(weekdayRow, c).Text))
            If wd <> "Sat" And wd <> "Sun" Then
                If IsTaskCellEmpty(wsOut.Cells(rowNum, c)) Then
                    wsOut.Cells(rowNum, c).Interior.Pattern = xlNone
                End If
            End If
        End If
    Next c
End Sub


Private Sub GetTwoWeekdaysFromPrev(ByVal wsPrev As Worksheet, ByVal rowNum As Long, _
                                   ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                   ByVal cStart As Long, ByVal cEnd As Long, _
                                   ByRef wd1 As String, ByRef wd2 As String)
    Dim c As Long, wd As String

    wd1 = ""
    wd2 = ""

    For c = cStart To cEnd
        If IsNumeric(wsPrev.Cells(dayRow, c).Value) Then
            If Not IsTaskCellEmpty(wsPrev.Cells(rowNum, c)) Then
                wd = Trim$(CStr(wsPrev.Cells(weekdayRow, c).Text))
                If wd <> "Sat" And wd <> "Sun" Then
                    If wd1 = "" Then
                        wd1 = wd
                    ElseIf wd2 = "" And wd <> wd1 Then
                        wd2 = wd
                        Exit For
                    End If
                End If
            End If
        End If
    Next c

    If wd1 <> "" And wd2 = "" Then wd2 = wd1
End Sub

Private Function GetRow23TuesdayStartToken(ByVal wsPrev As Worksheet, ByVal rowNum As Long, _
                                           ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                           ByVal cStart As Long, ByVal cEnd As Long) As String
    Dim c As Long
    Dim tok As String, lastTueTok As String

    lastTueTok = ""

    For c = cStart To cEnd
        If IsNumeric(wsPrev.Cells(dayRow, c).Value) Then
            If UCase$(Trim$(CStr(wsPrev.Cells(weekdayRow, c).Text))) = "TUE" Then
                tok = NormalizeLineToken(CStr(wsPrev.Cells(rowNum, c).Value))
                If tok <> "" Then lastTueTok = tok
            End If
        End If
    Next c

    If lastTueTok <> "" Then
        GetRow23TuesdayStartToken = NextLineToken(lastTueTok)
    Else
        tok = NormalizeLineToken(FindFirstTaskTextInRow(wsPrev, rowNum, cStart, cEnd))
        If tok <> "" Then
            GetRow23TuesdayStartToken = NextLineToken(tok)
        Else
            GetRow23TuesdayStartToken = "1/2"
        End If
    End If

    If GetRow23TuesdayStartToken = "" Then GetRow23TuesdayStartToken = "1/2"
End Function

Private Function GetRowsByLevelFrequency(ByVal ws As Worksheet, ByVal levelNum As Long, ByVal freqKey As String, _
                                         ByVal expectedCount As Long, ByVal rowStart As Long, ByVal rowEnd As Long) As Variant
    Dim arr() As Long
    Dim rows As Collection
    Dim r As Long, i As Long
    Dim curLevel As String, curFreq As String
    Dim personText As String

    ReDim arr(1 To expectedCount)
    Set rows = New Collection

    curLevel = ""
    curFreq = ""

    For r = rowStart To rowEnd
        If Trim$(CStr(ws.Cells(r, 3).Value)) <> "" Then
            curLevel = NormalizeKey(CStr(ws.Cells(r, 3).Value))
            curFreq = ""
        End If

        If Trim$(CStr(ws.Cells(r, 5).Value)) <> "" Then
            curFreq = NormalizeKey(CStr(ws.Cells(r, 5).Value))
        End If

        personText = Trim$(CStr(ws.Cells(r, 4).Value))
        If personText <> "" Then
            If MatchLevelKey(curLevel, levelNum) And MatchFreqKey(curFreq, freqKey) Then
                If rows.Count < expectedCount Then rows.Add r
            End If
        End If
    Next r

    For i = 1 To expectedCount
        If i <= rows.Count Then
            arr(i) = CLng(rows(i))
        Else
            arr(i) = 0
        End If
    Next i

    GetRowsByLevelFrequency = arr
End Function

Private Function FindFirstRowByLevelFrequency(ByVal ws As Worksheet, ByVal levelNum As Long, ByVal freqKey As String, _
                                              ByVal rowStart As Long, ByVal rowEnd As Long) As Long
    Dim rows As Variant
    rows = GetRowsByLevelFrequency(ws, levelNum, freqKey, 1, rowStart, rowEnd)
    FindFirstRowByLevelFrequency = CLng(rows(1))
End Function

Private Function NormalizeKey(ByVal s As String) As String
    Dim t As String
    t = UCase$(Trim$(s))
    t = Replace(t, " ", "")
    t = Replace(t, "-", "")
    t = Replace(t, "/", "")
    NormalizeKey = t
End Function

Private Function MatchLevelKey(ByVal curLevelKey As String, ByVal levelNum As Long) As Boolean
    MatchLevelKey = (InStr(curLevelKey, "LEVEL" & CStr(levelNum)) > 0)
End Function

Private Function MatchFreqKey(ByVal curFreqKey As String, ByVal freqKey As String) As Boolean
    Dim k As String
    k = UCase$(freqKey)

    If k = "BIWEEKLY" Then
        MatchFreqKey = (InStr(curFreqKey, "BIWEEKLY") > 0)
    ElseIf k = "MONTHLY" Then
        MatchFreqKey = (InStr(curFreqKey, "MONTHLY") > 0)
    ElseIf k = "WEEKLY" Then
        MatchFreqKey = (InStr(curFreqKey, "WEEKLY") > 0 And InStr(curFreqKey, "TWICE") = 0)
    ElseIf k = "TWICEWEEK" Then
        MatchFreqKey = (InStr(curFreqKey, "TWICEWEEK") > 0)
    Else
        MatchFreqKey = (curFreqKey = k)
    End If
End Function

Private Sub ForceWeekendEmpty(ByVal ws As Worksheet, ByVal weekdayRow As Long, _
                              ByVal cStart As Long, ByVal cEnd As Long, _
                              ByVal dataRowStart As Long, ByVal lastRow As Long)
    Dim c As Long, r As Long
    Dim lbl As String

    For c = cStart To cEnd
        lbl = Trim$(CStr(ws.Cells(weekdayRow, c).Text))
        If lbl = "Sat" Or lbl = "Sun" Then
            For r = dataRowStart To lastRow
                ClearCellSafe ws.Cells(r, c)
            Next r
        End If
    Next c
End Sub

Private Sub DeleteTrailingDayColumns(ByVal ws As Worksheet, ByVal y As Long, ByVal m As Long, _
                                     ByVal cStart As Long, ByVal cEnd As Long)
    Dim daysInMonth As Long, lastUsedDayCol As Long, c As Long

    daysInMonth = Day(dateSerial(y, m + 1, 0))
    lastUsedDayCol = cStart + daysInMonth - 1

    For c = cEnd To lastUsedDayCol + 1 Step -1
        ws.Columns(c).Delete
    Next c
End Sub

Private Sub PutValueWithFormat(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal colNum As Long, _
                               ByVal valueText As String, ByVal sampleCell As Range)
    If rowNum <= 0 Or colNum <= 0 Then Exit Sub

    If sampleCell Is Nothing Then
        SetCellSafe ws.Cells(rowNum, colNum), valueText
    Else
        sampleCell.Copy Destination:=ws.Cells(rowNum, colNum)
        SetCellSafe ws.Cells(rowNum, colNum), valueText
    End If
End Sub

Private Function FindBestSampleForValue(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal valueText As String, _
                                        ByVal cStart As Long, ByVal cEnd As Long) As Range
    Dim u As String
    u = UCase$(Trim$(valueText))

    If InStr(u, "MAINTENANCE") > 0 Then
        Set FindBestSampleForValue = FindSampleCellByKeyword(ws, rowNum, "MAINTENANCE", cStart, cEnd)
        If Not FindBestSampleForValue Is Nothing Then Exit Function
    End If

    If InStr(u, "LOGISTIC") > 0 Then
        Set FindBestSampleForValue = FindSampleCellByKeyword(ws, rowNum, "LOGISTIC", cStart, cEnd)
        If Not FindBestSampleForValue Is Nothing Then Exit Function
    End If

    If InStr(u, "LINE #") > 0 Then
        Set FindBestSampleForValue = FindFirstLineSampleCell(ws, rowNum, cStart, cEnd)
        If Not FindBestSampleForValue Is Nothing Then Exit Function
    End If

    Set FindBestSampleForValue = FindFirstNonEmptySampleCell(ws, rowNum, cStart, cEnd)
End Function

Private Function FindSampleCellByKeyword(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal keyword As String, _
                                         ByVal cStart As Long, ByVal cEnd As Long) As Range
    Dim c As Long, t As String
    For c = cStart To cEnd
        t = UCase$(Trim$(CStr(ws.Cells(rowNum, c).Value)))
        If InStr(t, keyword) > 0 Then
            Set FindSampleCellByKeyword = ws.Cells(rowNum, c)
            Exit Function
        End If
    Next c
End Function

Private Function FindFirstLineSampleCell(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal cStart As Long, ByVal cEnd As Long) As Range
    Dim c As Long
    For c = cStart To cEnd
        If NormalizeLineToken(CStr(ws.Cells(rowNum, c).Value)) <> "" Then
            Set FindFirstLineSampleCell = ws.Cells(rowNum, c)
            Exit Function
        End If
    Next c
End Function

Private Function FindFirstNonEmptySampleCell(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal cStart As Long, ByVal cEnd As Long) As Range
    Dim c As Long
    For c = cStart To cEnd
        If Not IsTaskCellEmpty(ws.Cells(rowNum, c)) Then
            Set FindFirstNonEmptySampleCell = ws.Cells(rowNum, c)
            Exit Function
        End If
    Next c
End Function

Private Function FindFirstTaskTextInRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal cStart As Long, ByVal cEnd As Long) As String
    Dim c As Long
    For c = cStart To cEnd
        If Not IsTaskCellEmpty(ws.Cells(rowNum, c)) Then
            FindFirstTaskTextInRow = CStr(ws.Cells(rowNum, c).Value)
            Exit Function
        End If
    Next c
    FindFirstTaskTextInRow = ""
End Function

Private Function FindFirstTaskCol(ByVal ws As Worksheet, ByVal rowNum As Long, _
                                  ByVal dayRow As Long, ByVal cStart As Long, ByVal cEnd As Long) As Long
    Dim c As Long
    For c = cStart To cEnd
        If IsNumeric(ws.Cells(dayRow, c).Value) Then
            If Not IsTaskCellEmpty(ws.Cells(rowNum, c)) Then
                FindFirstTaskCol = c
                Exit Function
            End If
        End If
    Next c
    FindFirstTaskCol = 0
End Function

Private Function LastBusinessDay(ByVal y As Long, ByVal m As Long) As Long
    Dim d As Date
    d = dateSerial(y, m + 1, 0)
    Select Case Weekday(d, vbSunday)
        Case vbSaturday: d = d - 1
        Case vbSunday: d = d - 2
    End Select
    LastBusinessDay = Day(d)
End Function

Private Function NextLevelTask(ByVal taskText As String) As String
    Dim t As String
    t = Replace(UCase$(taskText), " ", "")

    If InStr(t, "MAINTENANCE") > 0 Then
        NextLevelTask = "Maintenance"
        Exit Function
    End If

    If InStr(t, "LOGISTIC") > 0 Then
        NextLevelTask = "Logistic"
        Exit Function
    End If

    If InStr(t, "1/2") > 0 Then
        NextLevelTask = "Line #3/4"
    ElseIf InStr(t, "3/4") > 0 Then
        NextLevelTask = "Line #5/6"
    ElseIf InStr(t, "5/6") > 0 Then
        NextLevelTask = "Line #A/B"
    ElseIf InStr(t, "A/B") > 0 Then
        NextLevelTask = "Line #C"
    ElseIf InStr(t, "C") > 0 Then
        NextLevelTask = "Line #1/2"
    Else
        NextLevelTask = taskText
    End If
End Function

Private Function NormalizeLineToken(ByVal taskText As String) As String
    Dim t As String
    t = Replace(UCase$(taskText), " ", "")

    If InStr(t, "1/2") > 0 Then
        NormalizeLineToken = "1/2"
    ElseIf InStr(t, "3/4") > 0 Then
        NormalizeLineToken = "3/4"
    ElseIf InStr(t, "5/6") > 0 Then
        NormalizeLineToken = "5/6"
    ElseIf InStr(t, "A/B") > 0 Then
        NormalizeLineToken = "A/B"
    ElseIf InStr(t, "LINE#C") > 0 Or t = "C" Or InStr(t, "#C") > 0 Then
        NormalizeLineToken = "C"
    Else
        NormalizeLineToken = ""
    End If
End Function

Private Function NextLineToken(ByVal token As String) As String
    Select Case UCase$(token)
        Case "1/2": NextLineToken = "3/4"
        Case "3/4": NextLineToken = "5/6"
        Case "5/6": NextLineToken = "A/B"
        Case "A/B": NextLineToken = "C"
        Case "C": NextLineToken = "1/2"
        Case Else: NextLineToken = ""
    End Select
End Function

Private Function PrevLineToken(ByVal token As String) As String
    Select Case UCase$(token)
        Case "1/2": PrevLineToken = "C"
        Case "3/4": PrevLineToken = "1/2"
        Case "5/6": PrevLineToken = "3/4"
        Case "A/B": PrevLineToken = "5/6"
        Case "C": PrevLineToken = "A/B"
        Case Else: PrevLineToken = ""
    End Select
End Function

Private Function CalendarWeekOfMonth(ByVal y As Long, ByVal m As Long, ByVal d As Long) As Long
    Dim firstOffset As Long
    firstOffset = VBA.Weekday(VBA.dateSerial(y, m, 1), vbSunday) - 1
    CalendarWeekOfMonth = ((d + firstOffset - 1) \ 7) + 1
End Function

Private Function ColByCalendarWeekAndWeekday(ByVal ws As Worksheet, _
                                             ByVal y As Long, ByVal m As Long, _
                                             ByVal targetWeek As Long, ByVal wdShort As String, _
                                             ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                             ByVal cStart As Long, ByVal cEnd As Long) As Long
    Dim c As Long, d As Long
    For c = cStart To cEnd
        If IsNumeric(ws.Cells(dayRow, c).Value) Then
            d = CLng(ws.Cells(dayRow, c).Value)
            If CalendarWeekOfMonth(y, m, d) = targetWeek Then
                If UCase$(Trim$(CStr(ws.Cells(weekdayRow, c).Text))) = UCase$(wdShort) Then
                    ColByCalendarWeekAndWeekday = c
                    Exit Function
                End If
            End If
        End If
    Next c
    ColByCalendarWeekAndWeekday = 0
End Function

Private Function ColByWeekdayOccurrence(ByVal ws As Worksheet, ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                        ByVal cStart As Long, ByVal cEnd As Long, _
                                        ByVal weekdayShort As String, ByVal occurrence As Long) As Long
    Dim c As Long, cnt As Long
    cnt = 0

    For c = cStart To cEnd
        If IsNumeric(ws.Cells(dayRow, c).Value) Then
            If UCase$(Trim$(CStr(ws.Cells(weekdayRow, c).Text))) = UCase$(weekdayShort) Then
                cnt = cnt + 1
                If cnt = occurrence Then
                    ColByWeekdayOccurrence = c
                    Exit Function
                End If
            End If
        End If
    Next c

    ColByWeekdayOccurrence = 0
End Function

Private Function ColByDay(ByVal ws As Worksheet, ByVal rowDay As Long, _
                          ByVal cStart As Long, ByVal cEnd As Long, ByVal dayNum As Long) As Long
    Dim c As Long
    For c = cStart To cEnd
        If IsNumeric(ws.Cells(rowDay, c).Value) Then
            If CLng(ws.Cells(rowDay, c).Value) = dayNum Then
                ColByDay = c
                Exit Function
            End If
        End If
    Next c
    ColByDay = 0
End Function

Private Sub GetPrevMonthYear(ByVal y As Long, ByVal m As Long, ByRef py As Long, ByRef pm As Long)
    py = y
    pm = m - 1
    If pm = 0 Then
        pm = 12
        py = py - 1
    End If
End Sub

Private Function IsTaskCellEmpty(ByVal target As Range) As Boolean
    Dim t As String
    t = CStr(target.Value2)
    t = Replace(t, Chr$(160), "")
    t = Replace(t, vbCr, "")
    t = Replace(t, vbLf, "")
    IsTaskCellEmpty = (Len(Trim$(t)) = 0)
End Function

Private Sub CleanupLevel3BlankToWhite(ByVal ws As Worksheet, ByVal rowsL3 As Variant, _
                                      ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                      ByVal cStart As Long, ByVal cEnd As Long)
    Dim i As Long, r As Long, c As Long
    Dim wd As String

    For i = 1 To 5
        r = CLng(rowsL3(i))
        If r > 0 Then
            For c = cStart To cEnd
                If IsNumeric(ws.Cells(dayRow, c).Value) Then
                    wd = Trim$(CStr(ws.Cells(weekdayRow, c).Text))
                    If wd <> "Sat" And wd <> "Sun" Then
                        If IsTaskCellEmpty(ws.Cells(r, c)) Then
                            ws.Cells(r, c).ClearContents
                            ws.Cells(r, c).Interior.Pattern = xlSolid
                            ws.Cells(r, c).Interior.Color = vbWhite
                        End If
                    End If
                End If
            Next c
        End If
    Next i
End Sub

Private Sub ClearCellSafe(ByVal target As Range)
    On Error Resume Next
    If target.MergeCells Then
        If target.Address = target.MergeArea.Cells(1, 1).Address Then
            target.MergeArea.ClearContents
        End If
    Else
        target.ClearContents
    End If
    On Error GoTo 0
End Sub

Private Sub SetCellSafe(ByVal target As Range, ByVal valueText As String)
    On Error Resume Next
    If target.MergeCells Then
        target.MergeArea.Cells(1, 1).Value = valueText
    Else
        target.Value = valueText
    End If
    On Error GoTo 0
End Sub


Private Sub PaintBlankWeekdayWhite(ByVal ws As Worksheet, _
                                   ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                   ByVal cStart As Long, ByVal cEnd As Long, _
                                   ByVal rowStart As Long, ByVal rowEnd As Long)
    Dim r As Long, c As Long
    Dim wd As String

    For r = rowStart To rowEnd
        For c = cStart To cEnd
            If IsNumeric(ws.Cells(dayRow, c).Value) Then
                wd = Trim$(CStr(ws.Cells(weekdayRow, c).Text))
                If wd <> "Sat" And wd <> "Sun" Then
                    If IsTaskCellEmpty(ws.Cells(r, c)) Then
                        ws.Cells(r, c).Interior.Pattern = xlSolid
                        ws.Cells(r, c).Interior.Color = vbWhite
                    End If
                End If
            End If
        Next c
    Next r
End Sub


Private Function L1StartTokenByWeekdayFromPrev(ByVal wsPrev As Worksheet, ByVal rowNum As Long, _
                                               ByVal dayRow As Long, ByVal weekdayRow As Long, _
                                               ByVal cStart As Long, ByVal cEnd As Long, _
                                               ByVal wdShort As String) As String
    Dim c As Long, tok As String

    For c = cStart To cEnd
        If IsNumeric(wsPrev.Cells(dayRow, c).Value) Then
            If UCase$(Trim$(CStr(wsPrev.Cells(weekdayRow, c).Text))) = UCase$(wdShort) Then
                tok = NormalizeLineToken(CStr(wsPrev.Cells(rowNum, c).Value))
                If tok <> "" Then
                    L1StartTokenByWeekdayFromPrev = NextLineToken(tok)
                    Exit Function
                End If
            End If
        End If
    Next c

    L1StartTokenByWeekdayFromPrev = ""
End Function

Private Function L1DefaultStartToken(ByVal wsPrev As Worksheet, ByVal rowNum As Long, _
                                     ByVal cStart As Long, ByVal cEnd As Long) As String
    Dim tok As String

    tok = NormalizeLineToken(FindFirstTaskTextInRow(wsPrev, rowNum, cStart, cEnd))
    If tok = "" Then tok = "1/2"
    tok = NextLineToken(tok)
    If tok = "" Then tok = "3/4"

    L1DefaultStartToken = tok
End Function

Private Function FirstBusinessDayOfMonth(ByVal y As Long, ByVal m As Long) As Long
    Dim d As Date
    d = dateSerial(y, m, 1)

    Select Case Weekday(d, vbSunday)
        Case vbSaturday: d = d + 2
        Case vbSunday:   d = d + 1
    End Select

    FirstBusinessDayOfMonth = Day(d)
End Function

Private Function CountWeekendStartMonths(ByVal y As Long, ByVal mFrom As Long, ByVal mTo As Long) As Long
    Dim m As Long, wd As Long, cnt As Long

    cnt = 0
    If mFrom > mTo Then
        CountWeekendStartMonths = 0
        Exit Function
    End If

    For m = mFrom To mTo
        wd = Weekday(dateSerial(y, m, 1), vbSunday)
        If wd = vbSaturday Or wd = vbSunday Then
            cnt = cnt + 1
        End If
    Next m

    CountWeekendStartMonths = cnt
End Function

Private Function ExtractLastParenNumber(ByVal s As String) As Long
    Dim pClose As Long, pOpen As Long
    Dim token As String

    ExtractLastParenNumber = -1

    pClose = InStrRev(s, ")")
    If pClose = 0 Then Exit Function

    pOpen = InStrRev(Left$(s, pClose), "(")
    If pOpen = 0 Then Exit Function

    token = Trim$(Mid$(s, pOpen + 1, pClose - pOpen - 1))
    If token <> "" And token Like String$(Len(token), "#") Then
        ExtractLastParenNumber = CLng(token)
    End If
End Function

Private Function ReplaceLastParenNumber(ByVal s As String, ByVal newNum As Long) As String
    Dim pClose As Long, pOpen As Long
    Dim oldToken As String, numText As String

    pClose = InStrRev(s, ")")
    If pClose = 0 Then
        ReplaceLastParenNumber = s
        Exit Function
    End If

    pOpen = InStrRev(Left$(s, pClose), "(")
    If pOpen = 0 Then
        ReplaceLastParenNumber = s
        Exit Function
    End If

    oldToken = Mid$(s, pOpen + 1, pClose - pOpen - 1)
    numText = CStr(newNum)

    ' Keep zero padding if old token had it
    If Len(oldToken) > Len(numText) Then
        numText = Right$(String$(Len(oldToken), "0") & numText, Len(oldToken))
    End If

    ReplaceLastParenNumber = Left$(s, pOpen) & numText & Mid$(s, pClose)
End Function
