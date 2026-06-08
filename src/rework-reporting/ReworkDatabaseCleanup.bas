Attribute VB_Name = "ReworkDatabaseCleanup"
Option Explicit

Public Sub Run_All_Process()

    Dim wbRaw As Workbook
    Dim wbTemp As Workbook
    Dim wsRaw As Worksheet
    Dim wsTemp As Worksheet

    Dim rawPath As String
    Dim tempPath As String
    Dim lastRow As Long
    Dim writeRow As Long
    Dim r As Long

    ' ===== Soft coding: select files =====
    rawPath = PickWorkbookPath_Soft("Select RAW database workbook")
    If Len(rawPath) = 0 Then Exit Sub

    tempPath = PickWorkbookPath_Soft("Select TEMPLATE workbook")
    If Len(tempPath) = 0 Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error GoTo CleanFail

    ' ===== 1. open the file =====
    Set wbRaw = Workbooks.Open(rawPath)
    Set wbTemp = Workbooks.Open(tempPath)

    Set wsRaw = wbRaw.Sheets(1)
    Set wsTemp = wbTemp.Sheets(1)

    ' ===== 2.reset the template  =====
    wsTemp.Rows("2:" & wsTemp.Rows.Count).ClearContents

    lastRow = wsRaw.Cells(wsRaw.Rows.Count, "A").End(xlUp).Row
    writeRow = 2

    ' ===== 3. Raw -> Template  =====
    For r = 4 To lastRow

        If wsRaw.Cells(r, 1).Value <> "" Then

            wsTemp.Cells(writeRow, 1).Resize(1, 54).Value = _
            wsRaw.Cells(r, 1).Resize(1, 54).Value

            writeRow = writeRow + 1

        End If

    Next r

    ' ===== 4. post processing =====
    Remove_Duplicate_By_Tag wsTemp
    Delete_Good_Part_Rows wsTemp
    Add_OP_Prefix_To_F wsTemp
    Fill_F_From_K wsTemp
    Normalize_OP_For_ABC_Lines wsTemp
    Delete_QualityCheck_PopTeardown_Rows wsTemp
    Delete_Scrap_Rows wsTemp
    Compact_Data wsTemp

    ' ===== 5. alighnment =====
    wsTemp.Range(wsTemp.Cells(2, 1), wsTemp.Cells(writeRow - 1, 54)).HorizontalAlignment = xlLeft

    wbTemp.Save
    wbRaw.Close SaveChanges:=False
    wbTemp.Activate
    wsTemp.Activate

CleanExit:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "Rework database cleanup completed.", vbInformation
    Exit Sub

CleanFail:
    MsgBox "Rework cleanup failed: " & Err.Description, vbCritical
    Resume CleanExit

End Sub

Private Sub Remove_Duplicate_By_Tag(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim dict As Object
    Dim tagValue As String

    lastRow = ws.Cells(ws.Rows.Count, "E").End(xlUp).Row
    Set dict = CreateObject("Scripting.Dictionary")

    For i = lastRow To 2 Step -1

        tagValue = Trim(ws.Cells(i, "E").Value)

        If tagValue <> "" Then
            If dict.exists(tagValue) Then
                ws.Rows(i).Delete
            Else
                dict.Add tagValue, True
            End If
        End If

    Next i

End Sub


Private Sub Delete_Good_Part_Rows(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim textP As String
    Dim textN As String

    lastRow = ws.Cells(ws.Rows.Count, "P").End(xlUp).Row

    For i = lastRow To 2 Step -1

        ' =====  P coloumninspect =====
        textP = ws.Cells(i, "P").Value
        textP = Replace(textP, Chr(160), "")
        textP = Trim(textP)

        ' =====  N column inspect =====
        textN = ws.Cells(i, "N").Value
        textN = Replace(textN, Chr(160), "")
        textN = Trim(textN)

        ' ===== either one is Good Part remove all row  =====
        If InStr(1, textP, "Good Part", vbTextCompare) > 0 _
        Or InStr(1, textN, "Good Part", vbTextCompare) > 0 Then

            ws.Rows(i).Delete

        End If

    Next i

End Sub

Private Sub Add_OP_Prefix_To_F(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim val As String

    lastRow = ws.Cells(ws.Rows.Count, "F").End(xlUp).Row

    For i = 2 To lastRow

        If ws.Cells(i, "F").Value <> "" Then

            val = ws.Cells(i, "F").Value

            If Left(val, 3) <> "OP#" Then
                ws.Cells(i, "F").Value = "OP#" & val
            End If

        End If

    Next i

End Sub

Private Sub Fill_F_From_K(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim textValue As String
    Dim regex As Object
    Dim matches As Object

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "#\d+"
    regex.Global = False
    regex.IgnoreCase = True

    lastRow = ws.Cells(ws.Rows.Count, "K").End(xlUp).Row

    For i = 2 To lastRow

        If Trim(ws.Cells(i, "F").Value) = "" Then

            textValue = ws.Cells(i, "K").Value

            If regex.Test(textValue) Then

                Set matches = regex.Execute(textValue)

                ws.Cells(i, "F").NumberFormat = "@"
                ws.Cells(i, "F").Value = "OP" & matches(0).Value

            End If

        End If

    Next i

End Sub

Private Sub Delete_Scrap_Rows(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim cellText As String

    lastRow = ws.Cells(ws.Rows.Count, "P").End(xlUp).Row

    For i = lastRow To 2 Step -1

        cellText = ws.Cells(i, "P").Value
        cellText = Replace(cellText, Chr(160), "")
        cellText = Trim(cellText)

        If InStr(1, cellText, "scrap", vbTextCompare) > 0 Then
            ws.Rows(i).Delete
        End If

    Next i

End Sub

Private Sub Compact_Data(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then Exit Sub

    For i = lastRow To 2 Step -1

        If Application.WorksheetFunction.CountA(ws.Range("A" & i & ":BB" & i)) = 0 Then
            ws.Rows(i).Delete
        End If

    Next i

End Sub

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

Private Sub Delete_QualityCheck_PopTeardown_Rows(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim textK As String
    Dim textP As String
    Dim cleanedK As String
    Dim reasonJ As String

    lastRow = ws.Cells(ws.Rows.Count, "K").End(xlUp).Row

    For i = lastRow To 2 Step -1

        textK = NormalizeTextForCheck(ws.Cells(i, "K").Value)

        If InStr(1, textK, "QUALITY CHECK", vbTextCompare) > 0 Then

            textP = NormalizeTextForCheck(ws.Cells(i, "P").Value)
            cleanedK = StripQualityCheckSuffix(textK)
            reasonJ = ExtractWorkNgReason(cleanedK)

            If ShouldDeleteQualityCheckRow(cleanedK, reasonJ, textP) Then
                ws.Rows(i).Delete
            Else
                ws.Cells(i, "K").Value = cleanedK

                ws.Cells(i, "J").ClearContents
                If Len(reasonJ) > 0 Then
                    ws.Cells(i, "J").Value = reasonJ
                End If
            End If

        End If

    Next i

End Sub

Private Sub Normalize_OP_For_ABC_Lines(ws As Worksheet)

    Dim lastRow As Long
    Dim i As Long
    Dim lineValue As String
    Dim opValue As String

    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For i = 2 To lastRow

        lineValue = NormalizeTextForCheck(ws.Cells(i, "A").Value)
        opValue = NormalizeTextForCheck(ws.Cells(i, "F").Value)

        If IsLineABC(lineValue) Then
            Select Case UCase$(opValue)
                Case "OP#80"
                    ws.Cells(i, "F").Value = "OP#70"
                Case "OP#50"
                    ws.Cells(i, "F").Value = "OP#55"
            End Select
        End If

    Next i

End Sub

Private Function IsLineABC(ByVal lineValue As String) As Boolean

    Select Case UCase$(Trim$(lineValue))
        Case "A", "B", "C"
            IsLineABC = True
    End Select

End Function

Private Function NormalizeTextForCheck(ByVal v As Variant) As String

    Dim s As String

    s = CStr(v)
    s = Replace(s, Chr(160), " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")

    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    NormalizeTextForCheck = Trim$(s)

End Function

Private Function ShouldDeleteQualityCheckRow(ByVal cleanedK As String, ByVal reasonJ As String, ByVal textP As String) As Boolean

    If IsNumericLightCurtainReason(cleanedK, reasonJ) Then
        ShouldDeleteQualityCheckRow = True
        Exit Function
    End If

    If IsVisionOnlyReason(reasonJ) Then
        ShouldDeleteQualityCheckRow = True
        Exit Function
    End If

    If Len(textP) = 0 _
    Or InStr(1, textP, "teardown", vbTextCompare) > 0 _
    Or InStr(1, textP, "pop", vbTextCompare) > 0 Then
        ShouldDeleteQualityCheckRow = True
    End If

End Function

Private Function IsVisionOnlyReason(ByVal reasonText As String) As Boolean

    Dim regex As Object

    reasonText = Trim$(reasonText)
    If Len(reasonText) = 0 Then Exit Function

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "^VISION\s*\(#\s*\d+\s*\)$"
    regex.Global = False
    regex.IgnoreCase = True

    IsVisionOnlyReason = regex.Test(reasonText)

End Function

Private Function IsNumericLightCurtainReason(ByVal cleanedK As String, ByVal reasonJ As String) As Boolean

    Dim regex As Object

    If InStr(1, cleanedK, "NG TYPE: LIGHT CURTAIN -", vbTextCompare) = 0 Then Exit Function

    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = "^#\s*\d+$"
    regex.Global = False
    regex.IgnoreCase = True

    IsNumericLightCurtainReason = regex.Test(Trim$(reasonJ))

End Function

Private Function StripQualityCheckSuffix(ByVal textK As String) As String

    Dim parts() As String
    Dim part As Variant
    Dim token As String
    Dim resultText As String
    Dim regex As Object

    parts = Split(textK, "/")

    For Each part In parts
        token = Trim$(CStr(part))
        If Len(token) > 0 Then
            If UCase$(token) <> "QUALITY CHECK" Then
                If Len(resultText) = 0 Then
                    resultText = token
                Else
                    resultText = resultText & " / " & token
                End If
            End If
        End If
    Next part

    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True
    regex.Pattern = "QUALITY\s*CHECK"
    resultText = regex.Replace(resultText, "")

    resultText = NormalizeTextForCheck(resultText)
    Do While InStr(resultText, " / / ") > 0
        resultText = Replace(resultText, " / / ", " / ")
    Loop

    StripQualityCheckSuffix = Trim$(resultText)

    Do While Len(StripQualityCheckSuffix) > 0 And Right$(StripQualityCheckSuffix, 1) = "/"
        StripQualityCheckSuffix = Trim$(Left$(StripQualityCheckSuffix, Len(StripQualityCheckSuffix) - 1))
    Loop

End Function

Private Function ExtractWorkNgReason(ByVal cleanedK As String) As String

    Dim p As Long

    p = InStr(1, cleanedK, "WORK NG -", vbTextCompare)
    If p > 0 Then
        ExtractWorkNgReason = Trim$(Mid$(cleanedK, p + Len("WORK NG -")))
        Exit Function
    End If

    p = InStr(1, cleanedK, "VISUAL NG -", vbTextCompare)
    If p > 0 Then
        ExtractWorkNgReason = Trim$(Mid$(cleanedK, p + Len("VISUAL NG -")))
        Exit Function
    End If

    p = InStr(1, cleanedK, " - ", vbTextCompare)
    If p > 0 Then
        ExtractWorkNgReason = Trim$(Mid$(cleanedK, p + Len(" - ")))
    End If

End Function
