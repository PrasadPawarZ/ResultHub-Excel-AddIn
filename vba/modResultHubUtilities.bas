Attribute VB_Name = "modResultHubUtilities"
Option Explicit

Public Function RH_CleanText(ByVal value As Variant) As String
    If IsError(value) Or IsMissing(value) Or IsNull(value) Then
        RH_CleanText = vbNullString
    Else
        RH_CleanText = Trim$(Replace(Replace(CStr(value), vbCr, " "), vbLf, " "))
    End If
End Function

Public Function RH_NormalizeToken(ByVal value As Variant) As String
    RH_NormalizeToken = UCase$(Replace(Replace(RH_CleanText(value), ".", ""), " ", ""))
End Function

Public Function RH_ToDouble(ByVal value As Variant, Optional ByVal defaultValue As Double = 0#) As Double
    If IsNumeric(value) Then
        RH_ToDouble = CDbl(value)
    Else
        RH_ToDouble = defaultValue
    End If
End Function

Public Function RH_ToBoolean(ByVal value As Variant) As Boolean
    Select Case RH_NormalizeToken(value)
        Case "TRUE", "YES", "Y", "1"
            RH_ToBoolean = True
        Case Else
            RH_ToBoolean = False
    End Select
End Function

Public Function RH_EffectiveValue(ByVal cell As Range) As Variant
    If cell.MergeCells Then
        RH_EffectiveValue = cell.MergeArea.Cells(1, 1).Value
    Else
        RH_EffectiveValue = cell.Value
    End If
End Function

Public Function RH_LastUsedRow(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If found Is Nothing Then
        RH_LastUsedRow = 1
    Else
        RH_LastUsedRow = found.Row
    End If
End Function

Public Function RH_LastUsedColumn(ByVal ws As Worksheet) As Long
    Dim found As Range
    Set found = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    If found Is Nothing Then
        RH_LastUsedColumn = 1
    Else
        RH_LastUsedColumn = found.Column
    End If
End Function

Public Function RH_GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set RH_GetOrCreateSheet = wb.Worksheets(sheetName)
    On Error GoTo 0

    If RH_GetOrCreateSheet Is Nothing Then
        Set RH_GetOrCreateSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        RH_GetOrCreateSheet.Name = sheetName
    End If
End Function

Public Function RH_TableExists(ByVal wb As Workbook, ByVal tableName As String) As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject

    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                RH_TableExists = True
                Exit Function
            End If
        Next lo
    Next ws
End Function

Public Function RH_GetTable(ByVal wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject

    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set RH_GetTable = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Public Function RH_EnsureTable(ByVal ws As Worksheet, ByVal tableName As String, ByVal headers As Variant, ByVal startCell As String) As ListObject
    Dim wb As Workbook
    Dim existing As ListObject
    Dim headerCount As Long
    Dim i As Long
    Dim rng As Range

    Set wb = ws.Parent
    Set existing = RH_GetTable(wb, tableName)
    If Not existing Is Nothing Then
        Set RH_EnsureTable = existing
        Exit Function
    End If

    headerCount = UBound(headers) - LBound(headers) + 1
    Set rng = ws.Range(startCell).Resize(1, headerCount)

    For i = LBound(headers) To UBound(headers)
        rng.Cells(1, i - LBound(headers) + 1).Value = headers(i)
    Next i

    Set RH_EnsureTable = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    RH_EnsureTable.Name = tableName
    RH_EnsureTable.TableStyle = "TableStyleMedium2"
End Function

Public Sub RH_ClearTable(ByVal lo As ListObject)
    On Error Resume Next
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete
    On Error GoTo 0
End Sub

Public Sub RH_AppendRow(ByVal lo As ListObject, ByVal values As Variant)
    Dim row As ListRow
    Dim i As Long
    Dim lower As Long
    Dim upper As Long

    lower = LBound(values)
    upper = UBound(values)
    Set row = lo.ListRows.Add

    For i = lower To upper
        If i - lower + 1 <= lo.ListColumns.Count Then
            row.Range.Cells(1, i - lower + 1).Value = values(i)
        End If
    Next i
End Sub

Public Sub RH_AppendRows(ByVal lo As ListObject, ByVal rows As Collection)
    Dim oldRows As Long
    Dim newRows As Long
    Dim colCount As Long
    Dim data() As Variant
    Dim r As Long
    Dim c As Long
    Dim rowValues As Variant
    Dim outputRange As Range

    If rows Is Nothing Then Exit Sub
    If rows.Count = 0 Then Exit Sub

    RH_DebugCheckpoint "AppendRows start: " & lo.Name & " rows=" & rows.Count
    colCount = lo.ListColumns.Count
    If lo.DataBodyRange Is Nothing Then
        oldRows = 0
    Else
        oldRows = lo.DataBodyRange.Rows.Count
    End If

    newRows = rows.Count
    ReDim data(1 To newRows, 1 To colCount)

    For r = 1 To newRows
        rowValues = rows(r)
        For c = 1 To colCount
            If c - 1 + LBound(rowValues) <= UBound(rowValues) Then
                data(r, c) = rowValues(c - 1 + LBound(rowValues))
            End If
        Next c
    Next r

    lo.Resize lo.HeaderRowRange.Resize(oldRows + newRows + 1, colCount)
    RH_DebugCheckpoint "AppendRows resized: " & lo.Name
    Set outputRange = lo.DataBodyRange.Rows(oldRows + 1).Resize(newRows, colCount)
    outputRange.Value = data
    RH_DebugCheckpoint "AppendRows done: " & lo.Name
End Sub

Public Function RH_TableColumnIndex(ByVal lo As ListObject, ByVal columnName As String) As Long
    Dim i As Long

    For i = 1 To lo.ListColumns.Count
        If StrComp(lo.ListColumns(i).Name, columnName, vbTextCompare) = 0 Then
            RH_TableColumnIndex = i
            Exit Function
        End If
    Next i

    Err.Raise vbObjectError + 1101, "RH_TableColumnIndex", "Column not found: " & columnName
End Function

Public Function RH_FindCellContaining(ByVal ws As Worksheet, ByVal text As String) As Range
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim target As String

    target = UCase$(text)
    lastRow = RH_LastUsedRow(ws)
    lastCol = RH_LastUsedColumn(ws)

    For r = 1 To lastRow
        For c = 1 To lastCol
            If InStr(1, UCase$(RH_CleanText(RH_EffectiveValue(ws.Cells(r, c)))), target, vbTextCompare) > 0 Then
                Set RH_FindCellContaining = ws.Cells(r, c)
                Exit Function
            End If
        Next c
    Next r
End Function

Public Function RH_FindHeaderInRow(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal keywords As Variant) As Long
    Dim lastCol As Long
    Dim c As Long
    Dim k As Long
    Dim value As String

    lastCol = RH_LastUsedColumn(ws)
    For c = 1 To lastCol
        value = UCase$(RH_CleanText(RH_EffectiveValue(ws.Cells(headerRow, c))))
        For k = LBound(keywords) To UBound(keywords)
            If InStr(1, value, UCase$(CStr(keywords(k))), vbTextCompare) > 0 Then
                RH_FindHeaderInRow = c
                Exit Function
            End If
        Next k
    Next c
End Function

Public Function RH_IsInternalSheet(ByVal sheetName As String) As Boolean
    Select Case UCase$(sheetName)
        Case UCase$(RH_CONFIG_SHEET), UCase$(RH_SETUP_FORM_SHEET), UCase$(RH_SETUP_SHEET), _
             UCase$(RH_MANUAL_IMPORT_SHEET), _
             UCase$(RH_DATA_SHEET), UCase$(RH_VALIDATION_SHEET), _
             UCase$(RH_ANALYSIS_SHEET), UCase$(RH_DASHBOARD_SHEET), _
             UCase$(RH_AI_SHEET), UCase$(RH_AI_MODEL_PLAN_SHEET)
            RH_IsInternalSheet = True
    End Select
End Function

Public Function RH_TargetWorkbook(Optional ByVal createIfMissing As Boolean = True) As Workbook
    Dim wb As Workbook

    On Error Resume Next
    Set wb = Application.ActiveWorkbook
    On Error GoTo 0

    If Not wb Is Nothing Then
        If Not wb.IsAddin Then
            Set RH_TargetWorkbook = wb
            Exit Function
        End If
    End If

    For Each wb In Application.Workbooks
        If Not wb.IsAddin Then
            Set RH_TargetWorkbook = wb
            Exit Function
        End If
    Next wb

    If createIfMissing Then
        Set RH_TargetWorkbook = Application.Workbooks.Add
    End If
End Function

Public Function RH_BuildStudentKey(ByVal department As String, ByVal className As String, ByVal semester As String, _
                                   ByVal rollNo As String, ByVal enrollmentNo As String, ByVal seatNo As String) As String
    Dim stableId As String

    stableId = RH_CleanText(enrollmentNo)
    If Len(stableId) = 0 Then stableId = RH_CleanText(seatNo)
    If Len(stableId) = 0 Then stableId = RH_CleanText(rollNo)

    RH_BuildStudentKey = UCase$(department & "|" & className & "|" & semester & "|" & stableId)
End Function

Public Function RH_SafePercent(ByVal numerator As Double, ByVal denominator As Double) As Double
    If denominator = 0 Then
        RH_SafePercent = 0
    Else
        RH_SafePercent = numerator / denominator
    End If
End Function

Public Sub RH_SetBusy(ByVal isBusy As Boolean)
    If isBusy Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.StatusBar = "Result Hub is processing..."
    Else
        Application.StatusBar = False
        Application.DisplayAlerts = True
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
End Sub

Public Sub RH_ShowMessage(ByVal message As String, Optional ByVal style As VbMsgBoxStyle = vbInformation)
    If Not gRHSilentMode Then
        MsgBox message, style, RH_ADDIN_NAME
    End If
End Sub

Public Sub RH_AutoFitUsedRange(ByVal ws As Worksheet)
    Dim used As Range

    On Error Resume Next
    Set used = ws.UsedRange
    If Not used Is Nothing Then used.Columns.AutoFit
    On Error GoTo 0
End Sub

Public Sub RH_DebugCheckpoint(ByVal message As String)
    Dim fileNo As Integer
    Dim logPath As String

    If Not gRHSilentMode Then Exit Sub
    On Error Resume Next
    logPath = Environ$("TEMP") & Application.PathSeparator & "ResultHubDebug.log"
    fileNo = FreeFile
    Open logPath For Append As #fileNo
    Print #fileNo, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & message
    Close #fileNo
    On Error GoTo 0
End Sub
