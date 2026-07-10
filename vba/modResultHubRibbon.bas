Attribute VB_Name = "modResultHubRibbon"
Option Explicit

Public Sub RH_OnLoad(ByVal ribbon As IRibbonUI)
    Set gRHRibbon = ribbon
    RH_LoadDefaults
End Sub

Public Sub RH_DepartmentChanged(ByVal control As IRibbonControl, ByVal text As String)
    Dim wb As Workbook

    gRHDepartment = RH_DepartmentCodeFromText(text)
    Set wb = RH_TargetWorkbook(False)
    If Not wb Is Nothing Then RH_SetConfigValue wb, "Department", gRHDepartment
End Sub

Public Sub RH_SetAcademicYear(ByVal control As IRibbonControl)
    Dim wb As Workbook
    Dim value As String

    RH_LoadDefaults
    value = InputBox("Enter academic year, for example 2025-26:", RH_ADDIN_NAME, gRHAcademicYear)
    If Len(Trim$(value)) = 0 Then Exit Sub

    gRHAcademicYear = Trim$(value)
    Set wb = RH_TargetWorkbook(False)
    If Not wb Is Nothing Then RH_SetConfigValue wb, "AcademicYear", gRHAcademicYear
End Sub

Public Sub RH_SemesterSelected(ByVal control As IRibbonControl)
    Dim wb As Workbook

    Select Case control.Id
        Case "rhSem1": gRHSemester = "1"
        Case "rhSem2": gRHSemester = "2"
        Case "rhSem3": gRHSemester = "3"
        Case "rhSem4": gRHSemester = "4"
        Case "rhSem5": gRHSemester = "5"
        Case "rhSem6": gRHSemester = "6"
    End Select

    Set wb = RH_TargetWorkbook(False)
    If Not wb Is Nothing Then RH_SetConfigValue wb, "Semester", gRHSemester
End Sub

Public Sub RH_ClassSelected(ByVal control As IRibbonControl)
    Dim wb As Workbook

    Select Case control.Id
        Case "rhClassI": gRHClassName = "I"
        Case "rhClassII": gRHClassName = "II"
        Case "rhClassIII": gRHClassName = "III"
        Case "rhClassSS": gRHClassName = "SS"
    End Select

    Set wb = RH_TargetWorkbook(False)
    If Not wb Is Nothing Then RH_SetConfigValue wb, "ClassName", gRHClassName
End Sub

Public Sub RH_PrepareWorkbookButton(ByVal control As IRibbonControl)
    Dim wb As Workbook

    RH_LoadDefaults
    Set wb = RH_TargetWorkbook(True)
    RH_PrepareResultHubWorkbook wb, True
    RH_ShowMessage "Result Hub tables are ready in this workbook.", vbInformation
End Sub

Public Sub RH_SetupWizardButton(ByVal control As IRibbonControl)
    RH_OpenSetupWizard RH_TargetWorkbook(True)
End Sub

Public Sub RH_RefreshSetupRowsButton(ByVal control As IRibbonControl)
    RH_RefreshTermSubjectRows RH_TargetWorkbook(True)
End Sub

Public Sub RH_ApplySetupButton(ByVal control As IRibbonControl)
    RH_ApplySetupForm RH_TargetWorkbook(True)
End Sub

Public Sub RH_ValidateSetupButton(ByVal control As IRibbonControl)
    RH_ValidateSetup RH_TargetWorkbook(True)
End Sub

Public Sub RH_OpenSettingsButton(ByVal control As IRibbonControl)
    RH_OpenSettings RH_TargetWorkbook(True)
End Sub

Public Sub RH_BuildInputTemplateButton(ByVal control As IRibbonControl)
    RH_BuildInputTemplate RH_TargetWorkbook(True)
End Sub

Public Sub RH_BuildAllTemplatesButton(ByVal control As IRibbonControl)
    RH_BuildAllInputTemplates RH_TargetWorkbook(True)
End Sub

Public Sub RH_ManualImportSheetButton(ByVal control As IRibbonControl)
    RH_CreateManualImportSheet RH_TargetWorkbook(True)
End Sub

Public Sub RH_ImportFilesButton(ByVal control As IRibbonControl)
    RH_ImportSelectedFiles RH_TargetWorkbook(True)
End Sub

Public Sub RH_ImportFolderButton(ByVal control As IRibbonControl)
    RH_ImportFolder RH_TargetWorkbook(True)
End Sub

Public Sub RH_NormalizeActiveWorkbookButton(ByVal control As IRibbonControl)
    RH_NormalizeActiveWorkbook RH_TargetWorkbook(True)
End Sub

Public Sub RH_ImportActiveSheetButton(ByVal control As IRibbonControl)
    RH_ImportActiveSheet RH_TargetWorkbook(True)
End Sub

Public Sub RH_ImportManualPasteButton(ByVal control As IRibbonControl)
    RH_ImportManualPaste RH_TargetWorkbook(True)
End Sub

Public Sub RH_GenerateAnalysisButton(ByVal control As IRibbonControl)
    RH_GenerateAnalysis RH_TargetWorkbook(True)
End Sub

Public Sub RH_GenerateChartsButton(ByVal control As IRibbonControl)
    RH_GenerateCharts RH_TargetWorkbook(True)
End Sub

Public Sub RH_GenerateAIInsightsButton(ByVal control As IRibbonControl)
    RH_GenerateAIInsights RH_TargetWorkbook(True)
End Sub

Public Sub RH_AIModelPlanButton(ByVal control As IRibbonControl)
    RH_CreateAIModelPlan RH_TargetWorkbook(True)
End Sub

Public Sub RH_ShowValidationButton(ByVal control As IRibbonControl)
    RH_ShowValidationLog RH_TargetWorkbook(True)
End Sub

Public Sub RH_ClearDataButton(ByVal control As IRibbonControl)
    Dim wb As Workbook

    If MsgBox("Clear Result Hub structured tables in this workbook?", vbQuestion + vbYesNo, RH_ADDIN_NAME) = vbYes Then
        Set wb = RH_TargetWorkbook(True)
        RH_ClearEngineTables wb
        RH_ShowMessage "Result Hub data cleared.", vbInformation
    End If
End Sub

Public Sub RH_CreateDemoButton(ByVal control As IRibbonControl)
    RH_CreateDemoWorkbook
End Sub

Public Sub RH_AboutButton(ByVal control As IRibbonControl)
    RH_ShowMessage "Result Hub" & vbCrLf & _
                   "Excel add-in for student result evaluation, normalization, analysis, charts, and explainable AI insights." & vbCrLf & vbCrLf & _
                   "Workflow: Setup -> Import/Normalize -> Generate Analysis -> Generate Charts -> AI Insights.", _
                   vbInformation
End Sub

Private Function RH_DepartmentCodeFromText(ByVal text As String) As String
    Dim token As String

    token = UCase$(Trim$(text))
    Select Case True
        Case token = "CM" Or InStr(token, "COMPUTER") > 0
            RH_DepartmentCodeFromText = "CM"
        Case token = "IT" Or InStr(token, "INFORMATION") > 0
            RH_DepartmentCodeFromText = "IT"
        Case token = "ME" Or InStr(token, "MECHANICAL") > 0
            RH_DepartmentCodeFromText = "ME"
        Case token = "CE" Or InStr(token, "CIVIL") > 0
            RH_DepartmentCodeFromText = "CE"
        Case token = "EE" Or InStr(token, "ELECTRICAL") > 0
            RH_DepartmentCodeFromText = "EE"
        Case token = "CHEM" Or InStr(token, "CHEMICAL") > 0
            RH_DepartmentCodeFromText = "CHEM"
        Case token = "AIML" Or InStr(token, "ARTIFICIAL") > 0
            RH_DepartmentCodeFromText = "AIML"
        Case Else
            RH_DepartmentCodeFromText = token
    End Select
End Function
