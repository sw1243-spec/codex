Attribute VB_Name = "MonthlyReportGenerator"
Option Explicit

Public Sub CreateAllMonthsAndReplaceInside_SoftHybrid()
    On Error GoTo EH

    Dim templatePath As String
    Dim outputFolder As String
    Dim templateName As String
    Dim sourceMonth As String
    Dim newFileName As String
    Dim monthArray As Variant
    Dim i As Long

    Dim wb As Workbook
    Dim ws As Worksheet

    ' hard cording
    monthArray = Array("April", "May", "June", _
                       "July", "August", "September", _
                       "October", "November", "December")

    ' just value for soft
    templatePath = PickTemplateWorkbookPath()
    If Len(templatePath) = 0 Then Exit Sub

    outputFolder = PickOutputFolderPath()
    If Len(outputFolder) = 0 Then Exit Sub
    If Right$(outputFolder, 1) <> "\" Then outputFolder = outputFolder & "\"

    templateName = Mid$(templatePath, InStrRev(templatePath, "\") + 1)
    sourceMonth = DetectMonthToken(templateName)   ' find moth on filename if it's not march

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    For i = LBound(monthArray) To UBound(monthArray)

        newFileName = ReplaceMonthInFileName(templateName, sourceMonth, CStr(monthArray(i)))

        If Dir(outputFolder & newFileName) <> "" Then
            Kill outputFolder & newFileName
        End If

        FileCopy templatePath, outputFolder & newFileName

        Set wb = Workbooks.Open(outputFolder & newFileName)

        For Each ws In wb.Worksheets
            ws.Cells.Replace What:=sourceMonth, Replacement:=CStr(monthArray(i)), LookAt:=xlPart, MatchCase:=False
        Next ws

        wb.Close SaveChanges:=True
        Set wb = Nothing
    Next i

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "All monthly files created successfully.", vbInformation
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

Private Function PickTemplateWorkbookPath() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = "Select template workbook"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel Files", "*.xlsx;*.xlsm;*.xls"
        If .Show <> -1 Then Exit Function
        PickTemplateWorkbookPath = .SelectedItems(1)
    End With
End Function

Private Function PickOutputFolderPath() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)

    With fd
        .Title = "Select output folder"
        If .Show <> -1 Then Exit Function
        PickOutputFolderPath = .SelectedItems(1)
    End With
End Function

Private Function DetectMonthToken(ByVal textValue As String) As String
    Dim months As Variant
    Dim i As Long

    months = Array("January", "February", "March", "April", "May", "June", _
                   "July", "August", "September", "October", "November", "December")

    For i = LBound(months) To UBound(months)
        If InStr(1, textValue, CStr(months(i)), vbTextCompare) > 0 Then
            DetectMonthToken = CStr(months(i))
            Exit Function
        End If
    Next i

    DetectMonthToken = "March"
End Function

Private Function ReplaceMonthInFileName(ByVal fileName As String, ByVal fromMonth As String, ByVal toMonth As String) As String
    Dim dotPos As Long
    Dim nameOnly As String
    Dim ext As String

    If InStr(1, fileName, fromMonth, vbTextCompare) > 0 Then
        ReplaceMonthInFileName = Replace(fileName, fromMonth, toMonth, 1, -1, vbTextCompare)
        Exit Function
    End If

    '
    dotPos = InStrRev(fileName, ".")
    If dotPos > 0 Then
        nameOnly = Left$(fileName, dotPos - 1)
        ext = Mid$(fileName, dotPos)
    Else
        nameOnly = fileName
        ext = ""
    End If

    ReplaceMonthInFileName = nameOnly & "_" & toMonth & ext
End Function
