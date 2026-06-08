Attribute VB_Name = "ScrapImporter"
Option Explicit

Public Sub Import_Scrap_To_Master_Dynamic()
    Const MASTER_SHEET As String = "Data Base"
    Const SOURCE_SHEET As String = "Scrap Record Sheet"
    Const FILE_PREFIX As String = "23-058_Rev "
    Const ANCHOR_ROW As Long = 3
    Const DEST_TOP_ROW As Long = 3
    Const SOURCE_START_CELL As String = "F7"
    Const HEADER_CHECK_ROW As Long = 13
    Const DEST_MIN_COL As Long = 4   ' D

    Dim masterPath As String
    Dim sourceFolder As String
    Dim outputPath As String

    masterPath = PickWorkbookPath_Scrap("Select MASTER workbook template")
    If Len(masterPath) = 0 Then Exit Sub

    sourceFolder = PickFolderPath_Scrap("Select folder with Scrap files")
    If Len(sourceFolder) = 0 Then Exit Sub

    outputPath = PickSaveAsPath_Scrap("Save populated MASTER copy as", BuildDefaultOutputPath_Scrap(masterPath))
    If Len(outputPath) = 0 Then Exit Sub

    Import_Scrap_To_Master_Dynamic_Core _
        masterPath:=masterPath, _
        sourceFolder:=sourceFolder, _
        outputPath:=outputPath, _
        masterSheetName:=MASTER_SHEET, _
        sourceSheetName:=SOURCE_SHEET, _
        filePrefix:=FILE_PREFIX, _
        anchorRow:=ANCHOR_ROW, _
        destTopRow:=DEST_TOP_ROW, _
        sourceStartCell:=SOURCE_START_CELL, _
        headerCheckRow:=HEADER_CHECK_ROW, _
        destMinCol:=DEST_MIN_COL, _
        showCompletionMessage:=True
End Sub

Public Function Import_Scrap_To_Master_Dynamic_Core(ByVal masterPath As String, _
                                                    ByVal sourceFolder As String, _
                                                    ByVal outputPath As String, _
                                                    ByVal masterSheetName As String, _
                                                    ByVal sourceSheetName As String, _
                                                    ByVal filePrefix As String, _
                                                    ByVal anchorRow As Long, _
                                                    ByVal destTopRow As Long, _
                                                    ByVal sourceStartCell As String, _
                                                    ByVal headerCheckRow As Long, _
                                                    ByVal destMinCol As Long, _
                                                    Optional ByVal showCompletionMessage As Boolean = False) As String
    On Error GoTo EH

    Dim workingOutputPath As String

    Dim wbMaster As Workbook
    Dim wsMaster As Worksheet

    Dim files As Variant
    Dim i As Long
    Dim nextCol As Long

    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim keptCols As Collection

    Dim importedCount As Long
    Dim skippedCount As Long

    Dim skipReason As String
    Dim skipDetails As String
    Dim resultMsg As String
    Dim currentFile As String

    Dim startRow As Long
    Dim lastDataRow As Long
    Dim rowsToCopy As Long
    Dim sourceCol As Variant
    Dim errNumber As Long
    Dim errDescription As String

    outputPath = EnsureMatchingExtension_Scrap(outputPath, masterPath)
    If Not PrepareOutputTarget_Scrap(masterPath, outputPath) Then Exit Function
    workingOutputPath = BuildWorkingOutputPath_Scrap(outputPath)

    files = GetSortedScrapFiles_Scrap(sourceFolder, filePrefix, masterPath)
    If IsEmpty(files) Then
        If showCompletionMessage Then
            MsgBox "No matching Scrap files found.", vbInformation
        End If
        Import_Scrap_To_Master_Dynamic_Core = "No matching Scrap files found."
        Exit Function
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Set wbMaster = CreateResultWorkbookFromTemplate_Scrap(masterPath, workingOutputPath)

    On Error Resume Next
    Set wsMaster = Nothing
    Set wsMaster = wbMaster.Worksheets(masterSheetName)
    On Error GoTo EH

    If wsMaster Is Nothing Then
        Err.Raise vbObjectError + 8101, , "Sheet '" & masterSheetName & "' not found in MASTER workbook copy."
    End If

    nextCol = NextAppendColumnByRow_Scrap(wsMaster, anchorRow, destMinCol)

    For i = LBound(files) To UBound(files)
        currentFile = CStr(files(i))
        skipReason = vbNullString

        Set wbSrc = Nothing
        Set wsSrc = Nothing
        Set keptCols = Nothing

        On Error Resume Next
        Set wbSrc = Workbooks.Open(currentFile, ReadOnly:=True)
        If Err.Number <> 0 Then
            skipReason = "Workbook open failed: " & Err.Description
            Err.Clear
        End If
        On Error GoTo EH

        If wbSrc Is Nothing Then
            skippedCount = skippedCount + 1
            AppendSkipDetail_Scrap skipDetails, currentFile, skipReason
            GoTo NEXT_FILE
        End If

        On Error Resume Next
        Set wsSrc = wbSrc.Worksheets(sourceSheetName)
        If Err.Number <> 0 Then
            skipReason = "Sheet '" & sourceSheetName & "' not found"
            Err.Clear
        End If
        On Error GoTo EH

        If wsSrc Is Nothing Then
            skippedCount = skippedCount + 1
            AppendSkipDetail_Scrap skipDetails, currentFile, skipReason
            wbSrc.Close SaveChanges:=False
            Set wbSrc = Nothing
            GoTo NEXT_FILE
        End If

        Set keptCols = GetKeptSourceColumns_Scrap(wsSrc, sourceStartCell, headerCheckRow, lastDataRow, skipReason)

        If keptCols Is Nothing Then
            skippedCount = skippedCount + 1
            AppendSkipDetail_Scrap skipDetails, currentFile, skipReason
            wbSrc.Close SaveChanges:=False
            Set wbSrc = Nothing
            Set wsSrc = Nothing
            GoTo NEXT_FILE
        End If

        startRow = wsSrc.Range(sourceStartCell).Row
        rowsToCopy = lastDataRow - startRow + 1

        For Each sourceCol In keptCols
            wsMaster.Cells(destTopRow, nextCol).Resize(rowsToCopy, 1).Value = _
                wsSrc.Range(wsSrc.Cells(startRow, CLng(sourceCol)), wsSrc.Cells(lastDataRow, CLng(sourceCol))).Value
            nextCol = nextCol + 1
        Next sourceCol

        Debug.Print "IMPORTED | " & currentFile & " | kept columns: " & keptCols.Count & " | last row: " & lastDataRow

        importedCount = importedCount + 1

        wbSrc.Close SaveChanges:=False
        Set wbSrc = Nothing
        Set wsSrc = Nothing
        Set keptCols = Nothing

NEXT_FILE:
    Next i

    FinalizeResultWorkbookSave_Scrap wbMaster, outputPath
    Set wbMaster = Nothing

    resultMsg = "Well Done Oscar~!!." & vbCrLf & _
                "Imported: " & importedCount & vbCrLf & _
                "Skipped: " & skippedCount & vbCrLf & _
                "Saved As: " & outputPath

    If skippedCount > 0 Then
        resultMsg = resultMsg & vbCrLf & vbCrLf & _
                    "Skipped details:" & vbCrLf & _
                    skipDetails & vbCrLf & vbCrLf & _
                    "More details: VBA Immediate Window (Ctrl+G)"
    End If

    Import_Scrap_To_Master_Dynamic_Core = resultMsg

    If showCompletionMessage Then
        MsgBox resultMsg, vbInformation
    End If

CLEAN_EXIT:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Function

EH:
    errNumber = Err.Number
    errDescription = Err.Description

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    On Error Resume Next
    If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
    If Not wbMaster Is Nothing Then wbMaster.Close SaveChanges:=False
    If Len(workingOutputPath) > 0 Then
        If StrComp(NormalizePath_Scrap(workingOutputPath), NormalizePath_Scrap(outputPath), vbTextCompare) <> 0 Then
            SafeDeleteFile_Scrap workingOutputPath
        End If
    End If

    If showCompletionMessage Then
        MsgBox "Error " & errNumber & ": " & errDescription, vbCritical
    ElseIf errNumber <> 0 Then
        Import_Scrap_To_Master_Dynamic_Core = "ERROR " & errNumber & ": " & errDescription
    End If
End Function


Private Function PickWorkbookPath_Scrap(ByVal dialogTitle As String) As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = dialogTitle
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xlsx;*.xlsm;*.xls;*.xlsb"
        If .Show <> -1 Then Exit Function
        PickWorkbookPath_Scrap = .SelectedItems(1)
    End With
End Function

Private Function PickFolderPath_Scrap(ByVal dialogTitle As String) As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    With fd
        .Title = dialogTitle
        If .Show <> -1 Then Exit Function
        PickFolderPath_Scrap = .SelectedItems(1)
    End With
End Function

Private Function PickSaveAsPath_Scrap(ByVal dialogTitle As String, ByVal suggestedPath As String) As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogSaveAs)

    With fd
        .Title = dialogTitle
        .InitialFileName = suggestedPath
        If .Show <> -1 Then Exit Function
        PickSaveAsPath_Scrap = .SelectedItems(1)
    End With
End Function

Private Function BuildDefaultOutputPath_Scrap(ByVal templatePath As String) As String
    Dim folderPath As String
    Dim baseName As String
    Dim extensionText As String

    folderPath = GetParentFolderPath_Scrap(templatePath)
    baseName = GetFileBaseName_Scrap(templatePath)
    extensionText = GetFileExtension_Scrap(templatePath)

    BuildDefaultOutputPath_Scrap = folderPath & "\" & _
                                   baseName & " - Imported " & Format$(Now, "yyyy-mm-dd_hhmmss") & _
                                   extensionText
End Function

Private Function BuildWorkingOutputPath_Scrap(ByVal finalOutputPath As String) As String
    Dim folderPath As String
    Dim baseName As String
    Dim extensionText As String

    folderPath = GetParentFolderPath_Scrap(finalOutputPath)
    baseName = GetFileBaseName_Scrap(finalOutputPath)
    extensionText = GetFileExtension_Scrap(finalOutputPath)

    BuildWorkingOutputPath_Scrap = folderPath & "\" & _
                                   baseName & ".__working__" & Format$(Now, "yyyymmdd_hhnnss") & _
                                   extensionText
End Function

Private Function EnsureMatchingExtension_Scrap(ByVal outputPath As String, ByVal templatePath As String) As String
    Dim templateExtension As String
    Dim outputExtension As String

    templateExtension = GetFileExtension_Scrap(templatePath)
    outputExtension = GetFileExtension_Scrap(outputPath)

    If Len(outputExtension) = 0 Then
        EnsureMatchingExtension_Scrap = outputPath & templateExtension
    ElseIf StrComp(outputExtension, templateExtension, vbTextCompare) <> 0 Then
        EnsureMatchingExtension_Scrap = Left$(outputPath, Len(outputPath) - Len(outputExtension)) & templateExtension
    Else
        EnsureMatchingExtension_Scrap = outputPath
    End If
End Function

Private Function PrepareOutputTarget_Scrap(ByVal masterPath As String, ByVal outputPath As String) As Boolean
    Dim fso As Object

    Set fso = GetFileSystemObject_Scrap()

    If StrComp(NormalizePath_Scrap(masterPath), NormalizePath_Scrap(outputPath), vbTextCompare) = 0 Then
        MsgBox "Output file must be different from the original MASTER template.", vbExclamation
        Exit Function
    End If

    If fso.FileExists(outputPath) Then
        If MsgBox("Output file already exists:" & vbCrLf & outputPath & vbCrLf & vbCrLf & _
                  "Overwrite it?", vbQuestion + vbYesNo) <> vbYes Then
            Exit Function
        End If
    End If

    PrepareOutputTarget_Scrap = True
End Function

Private Function CreateResultWorkbookFromTemplate_Scrap(ByVal masterPath As String, ByVal outputPath As String) As Workbook
    Dim wbTemplate As Workbook
    Dim fso As Object

    Set wbTemplate = FindOpenWorkbookByPath_Scrap(masterPath)

    If wbTemplate Is Nothing Then
        Set fso = GetFileSystemObject_Scrap()
        fso.CopyFile masterPath, outputPath, True
    Else
        wbTemplate.SaveCopyAs outputPath
    End If

    Set CreateResultWorkbookFromTemplate_Scrap = Workbooks.Open(outputPath)
End Function

Private Sub FinalizeResultWorkbookSave_Scrap(ByRef wbResult As Workbook, ByVal finalOutputPath As String)
    Dim fileFormatId As Long

    fileFormatId = wbResult.FileFormat
    wbResult.Save

    If StrComp(NormalizePath_Scrap(wbResult.FullName), NormalizePath_Scrap(finalOutputPath), vbTextCompare) <> 0 Then
        wbResult.SaveAs fileName:=finalOutputPath, FileFormat:=fileFormatId
    End If
End Sub

Private Sub SafeDeleteFile_Scrap(ByVal filePath As String)
    Dim fso As Object

    On Error Resume Next
    Set fso = GetFileSystemObject_Scrap()
    If fso.FileExists(filePath) Then fso.DeleteFile filePath, True
    On Error GoTo 0
End Sub

Private Function FindOpenWorkbookByPath_Scrap(ByVal fullPath As String) As Workbook
    Dim wb As Workbook
    Dim target As String

    target = NormalizePath_Scrap(fullPath)

    For Each wb In Application.Workbooks
        If StrComp(NormalizePath_Scrap(wb.FullName), target, vbTextCompare) = 0 Then
            Set FindOpenWorkbookByPath_Scrap = wb
            Exit Function
        End If
    Next wb
End Function

Private Function NormalizePath_Scrap(ByVal p As String) As String
    NormalizePath_Scrap = Replace(p, "/", "\")
End Function

Private Function EnsureTrailingSlash_Scrap(ByVal folderPath As String) As String
    If Right$(folderPath, 1) = "\" Then
        EnsureTrailingSlash_Scrap = folderPath
    Else
        EnsureTrailingSlash_Scrap = folderPath & "\"
    End If
End Function

Private Function GetParentFolderPath_Scrap(ByVal filePath As String) As String
    Dim p As Long

    p = InStrRev(filePath, "\")
    If p > 0 Then
        GetParentFolderPath_Scrap = Left$(filePath, p - 1)
    Else
        GetParentFolderPath_Scrap = CurDir$
    End If
End Function

Private Function GetFileBaseName_Scrap(ByVal filePath As String) As String
    Dim fileName As String
    Dim dotPos As Long

    fileName = GetFileNameOnly_Scrap(filePath)
    dotPos = InStrRev(fileName, ".")

    If dotPos > 1 Then
        GetFileBaseName_Scrap = Left$(fileName, dotPos - 1)
    Else
        GetFileBaseName_Scrap = fileName
    End If
End Function

Private Function GetFileExtension_Scrap(ByVal filePath As String) As String
    Dim fileName As String
    Dim dotPos As Long

    fileName = GetFileNameOnly_Scrap(filePath)
    dotPos = InStrRev(fileName, ".")

    If dotPos > 0 Then
        GetFileExtension_Scrap = Mid$(fileName, dotPos)
    Else
        GetFileExtension_Scrap = vbNullString
    End If
End Function

Private Function NextAppendColumnByRow_Scrap(ByVal ws As Worksheet, ByVal anchorRow As Long, ByVal minCol As Long) As Long
    Dim searchRng As Range
    Dim lastUsedCell As Range

    Set searchRng = ws.Range(ws.Cells(anchorRow, minCol), ws.Cells(anchorRow, ws.Columns.Count))
    Set lastUsedCell = searchRng.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)

    If lastUsedCell Is Nothing Then
        NextAppendColumnByRow_Scrap = minCol
    Else
        NextAppendColumnByRow_Scrap = lastUsedCell.Column + 1
    End If
End Function

Private Function GetKeptSourceColumns_Scrap(ByVal ws As Worksheet, _
                                            ByVal startCellAddress As String, _
                                            ByVal headerRow As Long, _
                                            ByRef lastDataRow As Long, _
                                            ByRef failReason As String) As Collection
    On Error GoTo FAIL
    Const HEADER_STOP_BLANK_RUN As Long = 5

    Dim startCell As Range
    Dim firstCol As Long
    Dim startRow As Long
    Dim keptCols As Collection
    Dim c As Long
    Dim candidateCols() As Long
    Dim candidateCount As Long
    Dim blankRun As Long
    Dim seenUsableHeader As Boolean
    Dim colHasHeader As Boolean
    Dim colLastRow As Long
    Dim lastDataBackedCol As Long
    Dim idx As Long

    failReason = vbNullString
    lastDataRow = 0

    Set startCell = ws.Range(startCellAddress)
    firstCol = startCell.Column
    startRow = startCell.Row

    Set keptCols = New Collection

    For c = firstCol To ws.Columns.Count
        colHasHeader = Not IsCellBlankStrict_Scrap(ws.Cells(headerRow, c))

        If colHasHeader Then
            seenUsableHeader = True
            blankRun = 0
            candidateCount = candidateCount + 1
            ReDim Preserve candidateCols(1 To candidateCount)

            candidateCols(candidateCount) = c

            colLastRow = LastUsedRowInColumnFrom_Scrap(ws, c, startRow)

            If colLastRow > lastDataRow Then
                lastDataRow = colLastRow
            End If

            If colLastRow >= startRow Then
                lastDataBackedCol = c
            End If
        ElseIf seenUsableHeader Then
            If LastUsedRowInColumnFrom_Scrap(ws, c, startRow) >= startRow Then
                blankRun = 0
            Else
                blankRun = blankRun + 1
                If blankRun >= HEADER_STOP_BLANK_RUN Then Exit For
            End If
        End If
    Next c

    If candidateCount = 0 Then
        failReason = "All headers blank from " & ws.Cells(headerRow, firstCol).Address(False, False) & " onward"
        Exit Function
    End If

    If lastDataBackedCol = 0 Or lastDataRow < startRow Then
        failReason = "No data found under usable headers from row " & startRow
        Exit Function
    End If

    For idx = 1 To candidateCount
        If candidateCols(idx) <= lastDataBackedCol Then
            keptCols.Add candidateCols(idx)
        End If
    Next idx

    Set GetKeptSourceColumns_Scrap = keptCols
    Exit Function

FAIL:
    failReason = "Header scan failed: " & Err.Description
End Function

Private Function LastUsedRowInColumnFrom_Scrap(ByVal ws As Worksheet, ByVal sourceCol As Long, ByVal startRow As Long) As Long
    Dim searchRng As Range
    Dim lastDataCell As Range

    Set searchRng = ws.Range(ws.Cells(startRow, sourceCol), ws.Cells(ws.Rows.Count, sourceCol))
    Set lastDataCell = searchRng.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)

    If lastDataCell Is Nothing Then
        LastUsedRowInColumnFrom_Scrap = startRow - 1
    Else
        LastUsedRowInColumnFrom_Scrap = lastDataCell.Row
    End If
End Function

Private Function IsCellBlankStrict_Scrap(ByVal target As Range) As Boolean
    Dim t As String

    t = CStr(target.Value2)
    t = Replace(t, Chr$(160), "")
    t = Replace(t, vbCr, "")
    t = Replace(t, vbLf, "")

    IsCellBlankStrict_Scrap = (Len(Trim$(t)) = 0)
End Function

Private Function GetSortedScrapFiles_Scrap(ByVal folderPath As String, ByVal prefixText As String, ByVal masterPath As String) As Variant
    Dim cnt As Long

    Dim arrPath() As String
    Dim arrDate() As Double
    Dim arrName() As String

    Dim dt As Date
    Dim hasDate As Boolean
    Dim fso As Object
    Dim folderObj As Object
    Dim fileObj As Object
    Dim fullPath As String
    Dim fileName As String

    folderPath = EnsureTrailingSlash_Scrap(folderPath)

    Set fso = GetFileSystemObject_Scrap()
    Set folderObj = fso.GetFolder(folderPath)

    For Each fileObj In folderObj.files
        fileName = CStr(fileObj.Name)
        fullPath = CStr(fileObj.Path)

        If IsExcelFileName_Scrap(fileName) Then
            If Left$(fileName, 2) <> "~$" Then
                If StrComp(NormalizePath_Scrap(fullPath), NormalizePath_Scrap(masterPath), vbTextCompare) <> 0 Then
                    If InStr(1, fileName, prefixText, vbTextCompare) > 0 Then
                        cnt = cnt + 1
                        ReDim Preserve arrPath(1 To cnt)
                        ReDim Preserve arrDate(1 To cnt)
                        ReDim Preserve arrName(1 To cnt)

                        arrPath(cnt) = fullPath
                        arrName(cnt) = fileName

                        hasDate = ExtractDateFromFileName_Scrap(fileName, dt)
                        If hasDate Then
                            arrDate(cnt) = CDbl(dt)
                        Else
                            arrDate(cnt) = CDbl(DateSerial(9999, 12, 31))
                        End If
                    End If
                End If
            End If
        End If
    Next fileObj

    If cnt = 0 Then Exit Function

    SortFilesByDateThenName_Scrap arrPath, arrDate, arrName
    GetSortedScrapFiles_Scrap = arrPath
End Function

Private Function IsExcelFileName_Scrap(ByVal fileName As String) As Boolean
    Dim extensionText As String

    extensionText = LCase$(GetFileExtension_Scrap(fileName))
    IsExcelFileName_Scrap = (extensionText = ".xls" Or _
                             extensionText = ".xlsx" Or _
                             extensionText = ".xlsm" Or _
                             extensionText = ".xlsb")
End Function

Private Function GetFileSystemObject_Scrap() As Object
    Set GetFileSystemObject_Scrap = CreateObject("Scripting.FileSystemObject")
End Function

Private Sub SortFilesByDateThenName_Scrap(ByRef arrPath() As String, ByRef arrDate() As Double, ByRef arrName() As String)
    Dim i As Long
    Dim j As Long
    Dim tmpPath As String
    Dim tmpName As String
    Dim tmpDate As Double

    For i = LBound(arrPath) To UBound(arrPath) - 1
        For j = i + 1 To UBound(arrPath)
            If (arrDate(i) > arrDate(j)) Or _
               (arrDate(i) = arrDate(j) And StrComp(arrName(i), arrName(j), vbTextCompare) > 0) Then

                tmpPath = arrPath(i): arrPath(i) = arrPath(j): arrPath(j) = tmpPath
                tmpName = arrName(i): arrName(i) = arrName(j): arrName(j) = tmpName
                tmpDate = arrDate(i): arrDate(i) = arrDate(j): arrDate(j) = tmpDate
            End If
        Next j
    Next i
End Sub

Private Function ExtractDateFromFileName_Scrap(ByVal fileName As String, ByRef outDate As Date) As Boolean
    On Error GoTo FAIL

    Dim noExt As String
    Dim dotPos As Long

    Dim re As Object
    Dim matches As Object
    Dim m As Object

    Dim mm As Long
    Dim dd As Long
    Dim yy As Long

    dotPos = InStrRev(fileName, ".")
    If dotPos > 1 Then
        noExt = Left$(fileName, dotPos - 1)
    Else
        noExt = fileName
    End If

    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(\d{1,2})-(\d{1,2})-(\d{2,4})"
    re.Global = True
    re.IgnoreCase = True

    Set matches = re.Execute(noExt)
    If matches.Count = 0 Then GoTo FAIL

    Set m = matches(matches.Count - 1)

    mm = CLng(m.SubMatches(0))
    dd = CLng(m.SubMatches(1))
    yy = CLng(m.SubMatches(2))

    If yy < 100 Then yy = 2000 + yy

    outDate = DateSerial(yy, mm, dd)
    ExtractDateFromFileName_Scrap = True
    Exit Function

FAIL:
    ExtractDateFromFileName_Scrap = False
End Function

Private Sub AppendSkipDetail_Scrap(ByRef buffer As String, ByVal filePath As String, ByVal reasonText As String)
    Dim oneLine As String

    If Len(Trim$(reasonText)) = 0 Then
        reasonText = "Unknown reason"
    End If

    oneLine = GetFileNameOnly_Scrap(filePath) & " -> " & reasonText

    Debug.Print "SKIP | " & filePath & " | " & reasonText

    If Len(buffer) > 0 Then buffer = buffer & vbCrLf
    buffer = buffer & oneLine
End Sub

Private Function GetFileNameOnly_Scrap(ByVal filePath As String) As String
    Dim p As Long

    p = InStrRev(filePath, "\")
    If p > 0 Then
        GetFileNameOnly_Scrap = Mid$(filePath, p + 1)
    Else
        GetFileNameOnly_Scrap = filePath
    End If
End Function
