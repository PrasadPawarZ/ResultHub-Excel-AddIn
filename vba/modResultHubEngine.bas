Attribute VB_Name = "modResultHubEngine"
Option Explicit

Public Sub RH_PrepareResultHubWorkbook(Optional ByVal wb As Workbook, Optional ByVal clearExistingData As Boolean = False)
    Dim configSheet As Worksheet
    Dim dataSheet As Worksheet
    Dim validationSheet As Worksheet
    Dim lo As ListObject

    If wb Is Nothing Then Set wb = ActiveWorkbook
    RH_LoadDefaults
    RH_DebugCheckpoint "Prepare: start"

    Set configSheet = RH_GetOrCreateSheet(wb, RH_CONFIG_SHEET)
    RH_DebugCheckpoint "Prepare: config sheet"
    Set dataSheet = RH_GetOrCreateSheet(wb, RH_DATA_SHEET)
    RH_DebugCheckpoint "Prepare: data sheet"
    Set validationSheet = RH_GetOrCreateSheet(wb, RH_VALIDATION_SHEET)
    RH_DebugCheckpoint "Prepare: validation sheet"

    If Not RH_TableExists(wb, RH_TABLE_CONFIG) Then
        configSheet.Cells.Clear
        configSheet.Range("A1").Value = "Result Hub Configuration"
        configSheet.Range("A1").Font.Bold = True
        Set lo = RH_EnsureTable(configSheet, RH_TABLE_CONFIG, RH_DefaultHeaders(RH_TABLE_CONFIG), "A3")
        RH_DebugCheckpoint "Prepare: config table"
        RH_ClearTable lo
        RH_WriteDefaultConfig wb
        RH_DebugCheckpoint "Prepare: config defaults"
    End If

    Set lo = RH_EnsureTable(dataSheet, RH_TABLE_STUDENTS, RH_DefaultHeaders(RH_TABLE_STUDENTS), "A1")
    RH_DebugCheckpoint "Prepare: students table"
    If clearExistingData Then RH_ClearTable lo

    Set lo = RH_EnsureTable(dataSheet, RH_TABLE_MARKS, RH_DefaultHeaders(RH_TABLE_MARKS), "M1")
    RH_DebugCheckpoint "Prepare: marks table"
    If clearExistingData Then RH_ClearTable lo

    Set lo = RH_EnsureTable(dataSheet, RH_TABLE_STUDENT_RESULTS, RH_DefaultHeaders(RH_TABLE_STUDENT_RESULTS), "AK1")
    RH_DebugCheckpoint "Prepare: student results table"
    If clearExistingData Then RH_ClearTable lo

    Set lo = RH_EnsureTable(dataSheet, RH_TABLE_SUBJECT_RESULTS, RH_DefaultHeaders(RH_TABLE_SUBJECT_RESULTS), "BD1")
    RH_DebugCheckpoint "Prepare: subject results table"
    If clearExistingData Then RH_ClearTable lo

    Set lo = RH_EnsureTable(validationSheet, RH_TABLE_VALIDATION, RH_DefaultHeaders(RH_TABLE_VALIDATION), "A1")
    RH_DebugCheckpoint "Prepare: validation table"
    If clearExistingData Then RH_ClearTable lo

    RH_AutoFitUsedRange configSheet
    RH_DebugCheckpoint "Prepare: autofit config"
    RH_AutoFitUsedRange dataSheet
    RH_DebugCheckpoint "Prepare: autofit data"
    RH_AutoFitUsedRange validationSheet
    RH_DebugCheckpoint "Prepare: done"
End Sub

Public Sub RH_ClearEngineTables(Optional ByVal wb As Workbook)
    If wb Is Nothing Then Set wb = ActiveWorkbook

    RH_PrepareResultHubWorkbook wb, True
    RH_LogMessage wb, "Info", "Setup", "Structured tables were cleared and recreated.", wb.Name, vbNullString, 0, 0
End Sub

Public Sub RH_WriteDefaultConfig(ByVal wb As Workbook)
    Dim lo As ListObject

    Set lo = RH_GetTable(wb, RH_TABLE_CONFIG)
    If lo Is Nothing Then Exit Sub

    RH_AppendRow lo, Array("AcademicYear", gRHAcademicYear, "Academic year shown in reports.")
    RH_AppendRow lo, Array("Department", gRHDepartment, "Department code selected in Result Hub ribbon.")
    RH_AppendRow lo, Array("Semester", gRHSemester, "Default semester used when a sheet does not contain a semester label.")
    RH_AppendRow lo, Array("ClassName", gRHClassName, "Default class division used when a sheet name is not descriptive.")
    RH_AppendRow lo, Array("DefaultPassPercent", 40, "Default pass percentage for marks where no separate pass mark exists.")
    RH_AppendRow lo, Array("ATKTMaxFailedComponents", 2, "Maximum failed components to classify a student as ATKT.")
    RH_AppendRow lo, Array("DistinctionPercent", 75, "Minimum percentage for Distinction.")
    RH_AppendRow lo, Array("FirstClassPercent", 60, "Minimum percentage for First Class.")
    RH_AppendRow lo, Array("SecondClassPercent", 45, "Minimum percentage for Second Class.")
    RH_AppendRow lo, Array("PassClassPercent", 40, "Minimum percentage for Pass Class.")
End Sub

Public Function RH_ConfigValue(ByVal wb As Workbook, ByVal settingName As String, Optional ByVal fallback As String = "") As String
    Dim lo As ListObject
    Dim row As ListRow
    Dim settingCol As Long
    Dim valueCol As Long

    Set lo = RH_GetTable(wb, RH_TABLE_CONFIG)
    If lo Is Nothing Then
        RH_ConfigValue = fallback
        Exit Function
    End If
    If lo.DataBodyRange Is Nothing Then
        RH_ConfigValue = fallback
        Exit Function
    End If

    settingCol = RH_TableColumnIndex(lo, "Setting")
    valueCol = RH_TableColumnIndex(lo, "Value")

    For Each row In lo.ListRows
        If StrComp(RH_CleanText(row.Range.Cells(1, settingCol).Value), settingName, vbTextCompare) = 0 Then
            RH_ConfigValue = RH_CleanText(row.Range.Cells(1, valueCol).Value)
            Exit Function
        End If
    Next row

    RH_ConfigValue = fallback
End Function

Public Function RH_ConfigNumber(ByVal wb As Workbook, ByVal settingName As String, ByVal fallback As Double) As Double
    RH_ConfigNumber = RH_ToDouble(RH_ConfigValue(wb, settingName, CStr(fallback)), fallback)
End Function

Public Sub RH_SetConfigValue(ByVal wb As Workbook, ByVal settingName As String, ByVal settingValue As String)
    Dim lo As ListObject
    Dim row As ListRow
    Dim settingCol As Long
    Dim valueCol As Long

    RH_PrepareResultHubWorkbook wb, False
    Set lo = RH_GetTable(wb, RH_TABLE_CONFIG)
    settingCol = RH_TableColumnIndex(lo, "Setting")
    valueCol = RH_TableColumnIndex(lo, "Value")

    For Each row In lo.ListRows
        If StrComp(RH_CleanText(row.Range.Cells(1, settingCol).Value), settingName, vbTextCompare) = 0 Then
            row.Range.Cells(1, valueCol).Value = settingValue
            Exit Sub
        End If
    Next row

    RH_AppendRow lo, Array(settingName, settingValue, "User-defined setting.")
End Sub
