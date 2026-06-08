Attribute VB_Name = "DowntimeUpdater"
Option Explicit

Public Sub Update_Downtime_EOL_Final_Shift()
    On Error GoTo EH

    ' ================= VARIABLE DECLARATIONS =================
    Dim shiftAFound As Boolean, shiftBFound As Boolean
    Dim shiftAFileFound As Boolean, shiftBFileFound As Boolean
    Dim shiftAEOLFound As Boolean, shiftBEOLFound As Boolean

    Dim baseFolder As String, targetPath As String
    Dim subFolder As String, fileName As String, fullPath As String

    Dim wbSource As Workbook, wbTarget As Workbook
    Dim wsSource As Worksheet, wsTarget As Worksheet

    Dim i As Long, checkRow As Long, dateRow As Long
    Dim lastTargetRow As Long

    Dim folderList As Collection
    Dim folderItem As Variant
    Dim folderDate As Date

    Dim lineNumber As String
    Dim colIndex As Long, lastCol As Long
    Dim headerCell As Range
    Dim headerText As String

    Dim sumTotal As Double, sumInspected As Double
    Dim vTotal As Variant, vInspected As Variant

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' ================= PATH SETTINGS =================
    targetPath = Trim$(Environ$("DOWNTIME_TARGET_PATH"))
    If Len(targetPath) = 0 Then targetPath = PickTargetWorkbookPath()
    If Len(targetPath) = 0 Then GoTo SAFE_EXIT

    ' Pick base folder only (soft input)
    baseFolder = PickBaseFolderPath()
    If Len(baseFolder) = 0 Then GoTo SAFE_EXIT
    If Right$(baseFolder, 1) <> "\" Then baseFolder = baseFolder & "\"

    If Dir(baseFolder, vbDirectory) = "" Then
        MsgBox "Base folder not found: " & baseFolder, vbCritical
        GoTo SAFE_EXIT
    End If

    If Dir(targetPath) = "" Then
        MsgBox "Target file not found: " & targetPath, vbCritical
        GoTo SAFE_EXIT
    End If

    Set wbTarget = Workbooks.Open(targetPath)
    Set wsTarget = wbTarget.Worksheets(1)

    ' Limit date-row scan to used range in target date column (F)
    lastTargetRow = wsTarget.Cells(wsTarget.Rows.Count, 6).End(xlUp).Row
    If lastTargetRow < 2 Then lastTargetRow = 2

    ' ================= COLLECT DATE FOLDERS =================
    Set folderList = New Collection
    subFolder = Dir(baseFolder, vbDirectory)

    Do While subFolder <> ""
        If subFolder <> "." And subFolder <> ".." Then
            If (GetAttr(baseFolder & subFolder) And vbDirectory) = vbDirectory Then
                folderList.Add subFolder
            End If
        End If
        subFolder = Dir
    Loop

    ' ================= PROCESS EACH DATE =================
    For Each folderItem In folderList

        ' Parse folder name safely (MM.DD.YYYY) to avoid locale-dependent CDate parsing
        If Not TryParseFolderDate(CStr(folderItem), folderDate) Then GoTo NEXT_FOLDER

        dateRow = 0

        ' Find matching date row in target sheet
        For checkRow = 2 To lastTargetRow
            If IsDate(wsTarget.Cells(checkRow, 6).Value) Then
                If DateValue(wsTarget.Cells(checkRow, 6).Value) = folderDate Then
                    dateRow = checkRow
                    Exit For
                End If
            End If
        Next checkRow

        If dateRow > 0 Then

            ' Reset flags for this date
            shiftAFound = False
            shiftBFound = False
            shiftAFileFound = False
            shiftBFileFound = False
            shiftAEOLFound = False
            shiftBEOLFound = False

            ' ==========================================================
            ' ===================== PRODUCTION ==========================
            ' ==========================================================
            If Dir(baseFolder & folderItem & "\Production", vbDirectory) <> "" Then

                fileName = Dir(baseFolder & folderItem & "\Production\*.xls*")

                Do While fileName <> ""

                    If Left$(fileName, 2) <> "~$" Then

                        ' Track file existence per shift
                        If InStr(1, fileName, "1st", vbTextCompare) > 0 Then shiftAFileFound = True
                        If InStr(1, fileName, "2nd", vbTextCompare) > 0 Then shiftBFileFound = True

                        fullPath = baseFolder & folderItem & "\Production\" & fileName
                        Set wbSource = Workbooks.Open(fullPath)
                        Set wsSource = wbSource.Worksheets(1)

                        For i = 2 To wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row

                            If InStr(1, wsSource.Cells(i, 13).Value, "EOL", vbTextCompare) > 0 Then

                                ' 1st shift -> Shift A columns
                                If InStr(1, fileName, "1st", vbTextCompare) > 0 Then
                                    shiftAFound = True
                                    shiftAEOLFound = True

                                    wsTarget.Cells(dateRow, 7).Value = wsSource.Cells(i, 1).Value
                                    wsTarget.Cells(dateRow, 8).Value = wsSource.Cells(i, 8).Value
                                    wsTarget.Cells(dateRow, 9).Value = wsSource.Cells(i, 13).Value
                                    wsTarget.Cells(dateRow, 10).Value = wsSource.Cells(i, 4).Value
                                    wsTarget.Cells(dateRow, 11).Value = wsSource.Cells(i, 5).Value
                                    wsTarget.Cells(dateRow, 12).Value = wsSource.Cells(i, 6).Value

                                ' 2nd shift -> Shift B columns
                                ElseIf InStr(1, fileName, "2nd", vbTextCompare) > 0 Then
                                    shiftBFound = True
                                    shiftBEOLFound = True

                                    wsTarget.Cells(dateRow, 14).Value = wsSource.Cells(i, 1).Value
                                    wsTarget.Cells(dateRow, 15).Value = wsSource.Cells(i, 8).Value
                                    wsTarget.Cells(dateRow, 16).Value = wsSource.Cells(i, 13).Value
                                    wsTarget.Cells(dateRow, 17).Value = wsSource.Cells(i, 4).Value
                                    wsTarget.Cells(dateRow, 18).Value = wsSource.Cells(i, 5).Value
                                    wsTarget.Cells(dateRow, 19).Value = wsSource.Cells(i, 6).Value
                                End If

                            End If
                        Next i

                        wbSource.Close False
                        Set wbSource = Nothing
                    End If

                    fileName = Dir
                Loop
            End If

            ' ==========================================================
            ' ===== APPLY RULE: FILE EXISTS vs FILE NOT EXISTS ==========
            ' ==========================================================

            ' Shift A (1st)
            If shiftAFileFound = True Then
                If shiftAEOLFound = False Then
                    wsTarget.Cells(dateRow, 7).Value = "No Issue"
                    wsTarget.Cells(dateRow, 8).Value = "No Issue"
                    wsTarget.Cells(dateRow, 9).Value = "No Issue"
                    wsTarget.Cells(dateRow, 10).Value = "No Issue"
                    wsTarget.Cells(dateRow, 11).Value = "No Issue"
                    wsTarget.Cells(dateRow, 12).Value = "No Issue"
                End If
            Else
                wsTarget.Cells(dateRow, 7).Value = ""
                wsTarget.Cells(dateRow, 8).Value = ""
                wsTarget.Cells(dateRow, 9).Value = ""
                wsTarget.Cells(dateRow, 10).Value = ""
                wsTarget.Cells(dateRow, 11).Value = ""
                wsTarget.Cells(dateRow, 12).Value = ""
                wsTarget.Cells(dateRow, 13).Value = ""
            End If

            ' Shift B (2nd)
            If shiftBFileFound = True Then
                If shiftBEOLFound = False Then
                    wsTarget.Cells(dateRow, 14).Value = "No Issue"
                    wsTarget.Cells(dateRow, 15).Value = "No Issue"
                    wsTarget.Cells(dateRow, 16).Value = "No Issue"
                    wsTarget.Cells(dateRow, 17).Value = "No Issue"
                    wsTarget.Cells(dateRow, 18).Value = "No Issue"
                    wsTarget.Cells(dateRow, 19).Value = "No Issue"
                End If
            Else
                wsTarget.Cells(dateRow, 14).Value = ""
                wsTarget.Cells(dateRow, 15).Value = ""
                wsTarget.Cells(dateRow, 16).Value = ""
                wsTarget.Cells(dateRow, 17).Value = ""
                wsTarget.Cells(dateRow, 18).Value = ""
                wsTarget.Cells(dateRow, 19).Value = ""
                wsTarget.Cells(dateRow, 20).Value = ""
            End If

            ' ==========================================================
            ' ======================= QUALITY ===========================
            ' ==========================================================
            If Dir(baseFolder & folderItem & "\Quality", vbDirectory) <> "" Then

                fileName = Dir(baseFolder & folderItem & "\Quality\*.xls*")

                Do While fileName <> ""

                    If Left$(fileName, 2) <> "~$" Then

                        fullPath = baseFolder & folderItem & "\Quality\" & fileName
                        Set wbSource = Workbooks.Open(fullPath)
                        Set wsSource = wbSource.Worksheets(1)

                        ' ---------------- SUPERVISOR ----------------
                        If InStr(1, fileName, "Supervisor", vbTextCompare) > 0 _
                           Or InStr(1, fileName, "Superviosor", vbTextCompare) > 0 Then

                            ' 1st shift supervisor value
                            If InStr(1, fileName, "1st", vbTextCompare) > 0 Then
                                lineNumber = Trim$(CStr(wsTarget.Cells(dateRow, 7).Value))
                                If Len(lineNumber) > 0 And LCase$(lineNumber) <> "no issue" Then
                                    headerText = "Line " & lineNumber
                                    Set headerCell = wsSource.Rows(5).Find(What:=headerText, LookIn:=xlValues, LookAt:=xlWhole)
                                    If Not headerCell Is Nothing Then
                                        wsTarget.Cells(dateRow, 13).Value = wsSource.Cells(6, headerCell.Column).Value
                                    End If
                                End If
                            End If

                            ' 2nd shift supervisor value
                            If InStr(1, fileName, "2nd", vbTextCompare) > 0 Then
                                lineNumber = Trim$(CStr(wsTarget.Cells(dateRow, 14).Value))
                                If Len(lineNumber) > 0 And LCase$(lineNumber) <> "no issue" Then
                                    headerText = "Line " & lineNumber
                                    Set headerCell = wsSource.Rows(5).Find(What:=headerText, LookIn:=xlValues, LookAt:=xlWhole)
                                    If Not headerCell Is Nothing Then
                                        wsTarget.Cells(dateRow, 20).Value = wsSource.Cells(6, headerCell.Column).Value
                                    End If
                                End If
                            End If
                        End If

                        ' ---------------- INSPECTION ----------------
                        If InStr(1, fileName, "Inspection", vbTextCompare) > 0 Then

                            ' 1st shift inspection totals
                            If InStr(1, fileName, "1st", vbTextCompare) > 0 Then
                                lineNumber = Trim$(CStr(wsTarget.Cells(dateRow, 7).Value))
                                If Len(lineNumber) > 0 And LCase$(lineNumber) <> "no issue" Then
                                    lastCol = wsSource.Cells(3, wsSource.Columns.Count).End(xlToLeft).Column

                                    sumTotal = 0
                                    sumInspected = 0

                                    For colIndex = 1 To lastCol
                                        If Trim$(CStr(wsSource.Cells(3, colIndex).Value)) = lineNumber Then
                                            vTotal = wsSource.Cells(38, colIndex).Value
                                            vInspected = wsSource.Cells(39, colIndex).Value
                                            If IsNumeric(vTotal) Then sumTotal = sumTotal + CDbl(vTotal)
                                            If IsNumeric(vInspected) Then sumInspected = sumInspected + CDbl(vInspected)
                                        End If
                                    Next colIndex

                                    If InStr(1, CStr(wsTarget.Cells(dateRow, 11).Value), " - " & CStr(sumInspected), vbTextCompare) = 0 Then
                                        wsTarget.Cells(dateRow, 11).Value = CStr(wsTarget.Cells(dateRow, 11).Value) & " - " & CStr(sumInspected)
                                    End If

                                    If InStr(1, CStr(wsTarget.Cells(dateRow, 12).Value), " - " & CStr(sumTotal), vbTextCompare) = 0 Then
                                        wsTarget.Cells(dateRow, 12).Value = CStr(wsTarget.Cells(dateRow, 12).Value) & " - " & CStr(sumTotal)
                                    End If
                                End If
                            End If

                            ' 2nd shift inspection totals
                            If InStr(1, fileName, "2nd", vbTextCompare) > 0 Then
                                lineNumber = Trim$(CStr(wsTarget.Cells(dateRow, 14).Value))
                                If Len(lineNumber) > 0 And LCase$(lineNumber) <> "no issue" Then
                                    lastCol = wsSource.Cells(3, wsSource.Columns.Count).End(xlToLeft).Column

                                    sumTotal = 0
                                    sumInspected = 0

                                    For colIndex = 1 To lastCol
                                        If Trim$(CStr(wsSource.Cells(3, colIndex).Value)) = lineNumber Then
                                            vTotal = wsSource.Cells(38, colIndex).Value
                                            vInspected = wsSource.Cells(39, colIndex).Value
                                            If IsNumeric(vTotal) Then sumTotal = sumTotal + CDbl(vTotal)
                                            If IsNumeric(vInspected) Then sumInspected = sumInspected + CDbl(vInspected)
                                        End If
                                    Next colIndex

                                    If InStr(1, CStr(wsTarget.Cells(dateRow, 18).Value), " - " & CStr(sumInspected), vbTextCompare) = 0 Then
                                        wsTarget.Cells(dateRow, 18).Value = CStr(wsTarget.Cells(dateRow, 18).Value) & " - " & CStr(sumInspected)
                                    End If

                                    If InStr(1, CStr(wsTarget.Cells(dateRow, 19).Value), " - " & CStr(sumTotal), vbTextCompare) = 0 Then
                                        wsTarget.Cells(dateRow, 19).Value = CStr(wsTarget.Cells(dateRow, 19).Value) & " - " & CStr(sumTotal)
                                    End If
                                End If
                            End If
                        End If

                        wbSource.Close False
                        Set wbSource = Nothing
                    End If

                    fileName = Dir
                Loop
            End If

            ' ==========================================================
            ' ===== FINAL SUPERVISOR "No Issue" IF FILE EXISTS + NO EOL =====
            ' ==========================================================
            If shiftAFileFound = True And shiftAEOLFound = False _
               And Len(Trim$(CStr(wsTarget.Cells(dateRow, 13).Value))) = 0 Then
                wsTarget.Cells(dateRow, 13).Value = "No Issue"
            End If

            If shiftBFileFound = True And shiftBEOLFound = False _
               And Len(Trim$(CStr(wsTarget.Cells(dateRow, 20).Value))) = 0 Then
                wsTarget.Cells(dateRow, 20).Value = "No Issue"
            End If

        End If

NEXT_FOLDER:
    Next folderItem

    wbTarget.Save
    MsgBox "Production + Quality update completed.", vbInformation

SAFE_EXIT:
    On Error Resume Next
    If Not wbSource Is Nothing Then wbSource.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub

EH:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
    Resume SAFE_EXIT
End Sub

Private Function PickBaseFolderPath() As String
    Dim fd As FileDialog
    Dim initialFolder As String
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    initialFolder = Trim$(Environ$("DOWNTIME_SOURCE_ROOT"))

    With fd
        .Title = "Select base folder (date folders location)"
        .AllowMultiSelect = False
        If Len(initialFolder) > 0 Then .InitialFileName = initialFolder
        If .Show <> -1 Then Exit Function
        PickBaseFolderPath = .SelectedItems(1)
    End With
End Function

Private Function PickTargetWorkbookPath() As String
    Dim selectedPath As Variant

    selectedPath = Application.GetOpenFilename( _
        FileFilter:="Excel Files (*.xlsx;*.xlsm),*.xlsx;*.xlsm", _
        Title:="Select downtime target workbook")

    If VarType(selectedPath) = vbBoolean Then Exit Function
    PickTargetWorkbookPath = CStr(selectedPath)
End Function

Private Function TryParseFolderDate(ByVal folderName As String, ByRef outDate As Date) As Boolean
    Dim p() As String
    Dim mm As Long, dd As Long, yy As Long

    p = Split(folderName, ".")
    If UBound(p) <> 2 Then Exit Function

    On Error GoTo FAIL

    ' Expected folder format: MM.DD.YYYY
    mm = CLng(Trim$(p(0)))
    dd = CLng(Trim$(p(1)))
    yy = CLng(Trim$(p(2)))

    outDate = DateSerial(yy, mm, dd)
    TryParseFolderDate = True
    Exit Function

FAIL:
    TryParseFolderDate = False
End Function
