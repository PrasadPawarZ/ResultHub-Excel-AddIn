Attribute VB_Name = "modResultHubDemo"
Option Explicit

Public Sub RH_CreateDemoWorkbook()
    Dim wb As Workbook

    RH_SetBusy True
    On Error GoTo CleanFail

    Set wb = RH_CreateDemoWorkbookCore()
    wb.Worksheets(RH_DASHBOARD_SHEET).Activate

    RH_SetBusy False
    RH_ShowMessage "Demo workbook created. Check RH Data, RH Analysis, and RH Dashboard.", vbInformation
    Exit Sub

CleanFail:
    RH_SetBusy False
    RH_ShowMessage "Demo creation failed: " & Err.Description, vbExclamation
End Sub

Public Sub RH_RunSmokeTest(Optional ByVal outputPath As String = "")
    Dim wb As Workbook
    Dim oldSilentMode As Boolean

    oldSilentMode = gRHSilentMode
    gRHSilentMode = True
    RH_SetBusy True
    On Error GoTo CleanFail

    Set wb = RH_CreateDemoWorkbookCore()
    RH_DebugCheckpoint "SmokeTest: demo core done"
    If Len(outputPath) > 0 Then
        RH_DebugCheckpoint "SmokeTest: save start"
        wb.SaveAs outputPath, xlOpenXMLWorkbook
        RH_DebugCheckpoint "SmokeTest: save done"
    End If

CleanExit:
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Exit Sub

CleanFail:
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Err.Raise Err.Number, "RH_RunSmokeTest", Err.Description
End Sub

Public Sub RH_RunWorkbookFileTest(ByVal inputPath As String, Optional ByVal outputPath As String = "")
    Dim wb As Workbook
    Dim oldSilentMode As Boolean

    oldSilentMode = gRHSilentMode
    gRHSilentMode = True
    RH_SetBusy True
    On Error GoTo CleanFail

    Set wb = Application.Workbooks.Open(inputPath, ReadOnly:=False, UpdateLinks:=False)
    RH_PrepareResultHubWorkbook wb, True
    RH_NormalizeWorkbook wb, wb
    RH_GenerateAnalysis wb
    RH_GenerateCharts wb

    If Len(outputPath) > 0 Then
        wb.SaveAs outputPath, xlOpenXMLWorkbook
    End If

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Exit Sub

CleanFail:
    Dim message As String
    message = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Err.Raise Err.Number, "RH_RunWorkbookFileTest", message
End Sub

Public Sub RH_RunSmokeStage(ByVal stageName As String, Optional ByVal outputPath As String = "")
    Dim wb As Workbook
    Dim oldSilentMode As Boolean
    Dim stageToken As String

    oldSilentMode = gRHSilentMode
    gRHSilentMode = True
    RH_SetBusy True
    On Error GoTo CleanFail

    stageToken = UCase$(Trim$(stageName))
    Set wb = Application.Workbooks.Add
    wb.Worksheets(1).Name = "FYCM-I"
    RH_WriteDemoClassSheet wb.Worksheets("FYCM-I"), "FYCM-I", "1"

    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    wb.Worksheets(wb.Worksheets.Count).Name = "SYCM-II"
    RH_WriteDemoClassSheet wb.Worksheets("SYCM-II"), "SYCM-II", "3"

    If stageToken = "SHEETS" Then GoTo SaveAndExit

    RH_PrepareResultHubWorkbook wb, True
    If stageToken = "PREPARE" Then GoTo SaveAndExit

    RH_NormalizeWorkbook wb, wb
    If stageToken = "NORMALIZE" Then GoTo SaveAndExit

    RH_GenerateAnalysis wb
    If stageToken = "ANALYSIS" Then GoTo SaveAndExit

    RH_GenerateCharts wb

SaveAndExit:
    If Len(outputPath) > 0 Then
        wb.SaveAs outputPath, xlOpenXMLWorkbook
    End If

CleanExit:
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Exit Sub

CleanFail:
    Dim message As String
    message = Err.Description
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Err.Raise Err.Number, "RH_RunSmokeStage", message
End Sub

Public Sub RH_RunSetupFormSmoke(Optional ByVal outputPath As String = "")
    Dim wb As Workbook
    Dim oldSilentMode As Boolean
    Dim countsTable As ListObject

    oldSilentMode = gRHSilentMode
    gRHSilentMode = True
    RH_SetBusy True
    On Error GoTo CleanFail

    RH_DebugCheckpoint "SetupSmoke: start"
    Set wb = Application.Workbooks.Add
    RH_DebugCheckpoint "SetupSmoke: workbook added"
    RH_CreateSetupForm wb
    RH_DebugCheckpoint "SetupSmoke: form created"
    wb.Worksheets(RH_SETUP_FORM_SHEET).Range("B5").Value = "Computer Engineering Diploma"
    wb.Worksheets(RH_SETUP_FORM_SHEET).Range("E5").Value = 3
    wb.Worksheets(RH_SETUP_FORM_SHEET).Range("E6").Value = 2
    wb.Worksheets(RH_SETUP_FORM_SHEET).Range("E7").Value = 6
    RH_RefreshTermSubjectRows wb
    RH_DebugCheckpoint "SetupSmoke: rows refreshed"

    Set countsTable = RH_GetTable(wb, RH_TABLE_TERM_SUBJECT_COUNTS)
    If Not countsTable Is Nothing Then
        If Not countsTable.DataBodyRange Is Nothing Then
            countsTable.DataBodyRange.Cells(1, RH_TableColumnIndex(countsTable, "SubjectCount")).Value = 5
            countsTable.DataBodyRange.Cells(2, RH_TableColumnIndex(countsTable, "SubjectCount")).Value = 7
        End If
    End If
    RH_DebugCheckpoint "SetupSmoke: counts edited"

    RH_ApplySetupForm wb
    RH_DebugCheckpoint "SetupSmoke: setup applied"
    RH_BuildAllInputTemplates wb
    RH_DebugCheckpoint "SetupSmoke: templates built"
    If Len(outputPath) > 0 Then
        RH_DebugCheckpoint "SetupSmoke: save start"
        wb.SaveAs outputPath, xlOpenXMLWorkbook
        RH_DebugCheckpoint "SetupSmoke: save done"
    End If

CleanExit:
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Exit Sub

CleanFail:
    Dim message As String
    message = Err.Description
    RH_SetBusy False
    gRHSilentMode = oldSilentMode
    Err.Raise Err.Number, "RH_RunSetupFormSmoke", message
End Sub

Private Function RH_CreateDemoWorkbookCore() As Workbook
    Dim wb As Workbook

    Set wb = Application.Workbooks.Add
    wb.Worksheets(1).Name = "FYCM-I"
    RH_WriteDemoClassSheet wb.Worksheets("FYCM-I"), "FYCM-I", "1"

    wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    wb.Worksheets(wb.Worksheets.Count).Name = "SYCM-II"
    RH_WriteDemoClassSheet wb.Worksheets("SYCM-II"), "SYCM-II", "3"

    RH_PrepareResultHubWorkbook wb, True
    RH_DebugCheckpoint "DemoCore: prepared"
    RH_NormalizeWorkbook wb, wb
    RH_DebugCheckpoint "DemoCore: normalized"
    RH_GenerateAnalysis wb
    RH_DebugCheckpoint "DemoCore: analysis"
    RH_GenerateCharts wb
    RH_DebugCheckpoint "DemoCore: charts"
    RH_GenerateDemoAI wb
    RH_DebugCheckpoint "DemoCore: ai"

    Set RH_CreateDemoWorkbookCore = wb
End Function

Private Sub RH_GenerateDemoAI(ByVal wb As Workbook)
    Dim oldSilentMode As Boolean

    oldSilentMode = gRHSilentMode
    gRHSilentMode = True
    On Error GoTo CleanExit
    RH_DebugCheckpoint "DemoAI: start"
    RH_GenerateAIInsights wb
    RH_DebugCheckpoint "DemoAI: done"

CleanExit:
    gRHSilentMode = oldSilentMode
End Sub

Private Sub RH_WriteDemoClassSheet(ByVal ws As Worksheet, ByVal className As String, ByVal semester As String)
    Dim students As Variant
    Dim i As Long
    Dim r As Long

    ws.Range("B2").Value = "Date:"
    ws.Range("C2").Value = Date
    ws.Range("B3").Value = "Sem:"
    ws.Range("C3").Value = semester
    ws.Range("B5:E5").Value = Array("", "", "", "")
    ws.Range("F5:I5").Value = Array("ENG-22101", "", "", "")
    ws.Range("J5:M5").Value = Array("BSC-22102", "", "", "")
    ws.Range("N5:Q5").Value = Array("BMS-22103", "", "", "")
    ws.Range("F6:Q6").Value = Array("TH-ESE", "TH-PA", "PR-ESE", "PR-PA", "TH-ESE", "TH-PA", "PR-ESE", "PR-PA", "TH-ESE", "TH-PA", "PR-ESE", "PR-PA")
    ws.Range("B7:Q7").Value = Array("Roll No.", "Enrollment No.", "Name of Student", "Seat No.", 70, 30, 25, 25, 70, 30, 25, 25, 70, 30, 25, 25)

    students = Array( _
        Array(1, "240001", className & "-Student-1", "5001", 63, 25, 22, 23, 58, 24, 22, 23, 61, 24, 21, 23), _
        Array(2, "240002", className & "-Student-2", "5002", 45, 22, 20, 22, 40, 20, 19, 20, 43, 19, 20, 21), _
        Array(3, "240003", className & "-Student-3", "5003", 70, 28, 24, 24, 68, 29, 24, 24, 69, 28, 24, 24), _
        Array(4, "240004", className & "-Student-4", "5004", "AB", 20, 18, 20, 44, 20, 19, 20, 38, 18, 19, 18), _
        Array(5, "240005", className & "-Student-5", "5005", 56, 24, 21, 21, 52, 24, 20, 20, 50, 23, 21, 20) _
    )

    For i = LBound(students) To UBound(students)
        r = 8 + i
        ws.Range("B" & r & ":Q" & r).Value = students(i)
    Next i

    ws.Range("B5:Q7").Font.Bold = True
    RH_AutoFitUsedRange ws
End Sub
