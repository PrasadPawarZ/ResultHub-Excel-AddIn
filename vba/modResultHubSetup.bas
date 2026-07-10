Attribute VB_Name = "modResultHubSetup"
Option Explicit

Private Const RH_FORM_PROGRAM_NAME As String = "B5"
Private Const RH_FORM_COURSE_LEVEL As String = "B6"
Private Const RH_FORM_ACADEMIC_SYSTEM As String = "B7"
Private Const RH_FORM_BOARD As String = "B8"
Private Const RH_FORM_DEPARTMENT As String = "B9"
Private Const RH_FORM_ACADEMIC_YEAR As String = "B10"
Private Const RH_FORM_YEARS As String = "E5"
Private Const RH_FORM_TERMS_PER_YEAR As String = "E6"
Private Const RH_FORM_DEFAULT_SUBJECTS As String = "E7"
Private Const RH_FORM_COMPONENT_PLAN As String = "E8"
Private Const RH_FORM_PASSING_RULE As String = "E9"

Public Sub RH_OpenSetupWizard(Optional ByVal wb As Workbook)
    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    RH_CreateSetupForm wb
    RH_ShowMessage "Setup form is ready. Fill the form once, edit semester subject counts, then click Apply Setup.", vbInformation
End Sub

Public Sub RH_OpenSettings(Optional ByVal wb As Workbook)
    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    RH_CreateSetupSheets wb, "Computer Engineering", "Diploma", 3, 2, 6, False
    wb.Worksheets(RH_SETUP_SHEET).Activate
End Sub

Public Sub RH_CreateSetupForm(Optional ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim countsTable As ListObject

    RH_DebugCheckpoint "SetupForm: start"
    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    RH_LoadDefaults
    RH_PrepareResultHubWorkbook wb, False
    RH_DebugCheckpoint "SetupForm: prepared"

    Set ws = RH_GetOrCreateSheet(wb, RH_SETUP_FORM_SHEET)
    RH_DeleteTables ws
    ws.Cells.Clear
    RH_DebugCheckpoint "SetupForm: sheet cleared"

    RH_DrawSetupForm ws
    RH_DebugCheckpoint "SetupForm: form drawn"
    Set countsTable = RH_EnsureTable(ws, RH_TABLE_TERM_SUBJECT_COUNTS, RH_DefaultHeaders(RH_TABLE_TERM_SUBJECT_COUNTS), "A15")
    countsTable.TableStyle = "TableStyleMedium4"
    RH_WriteTermSubjectCountRows countsTable, 3, 2, 6
    RH_DebugCheckpoint "SetupForm: counts written"
    RH_AddSetupFormButtons ws
    RH_FormatSetupForm ws
    ws.Activate
    RH_DebugCheckpoint "SetupForm: done"
End Sub

Public Sub RH_RefreshTermSubjectRows(Optional ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim countsTable As ListObject
    Dim yearsCount As Long
    Dim termsPerYear As Long
    Dim defaultSubjects As Long

    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    Set ws = RH_GetOrCreateSheet(wb, RH_SETUP_FORM_SHEET)
    If RH_GetTable(wb, RH_TABLE_TERM_SUBJECT_COUNTS) Is Nothing Then
        RH_CreateSetupForm wb
        Set ws = wb.Worksheets(RH_SETUP_FORM_SHEET)
    End If

    yearsCount = RH_FormLong(ws.Range(RH_FORM_YEARS).Value, 3, 1, 10)
    termsPerYear = RH_FormLong(ws.Range(RH_FORM_TERMS_PER_YEAR).Value, 2, 1, 4)
    defaultSubjects = RH_FormLong(ws.Range(RH_FORM_DEFAULT_SUBJECTS).Value, 6, 1, 20)

    Set countsTable = RH_GetTable(wb, RH_TABLE_TERM_SUBJECT_COUNTS)
    RH_ClearTable countsTable
    RH_WriteTermSubjectCountRows countsTable, yearsCount, termsPerYear, defaultSubjects
    RH_FormatSetupForm ws
    RH_ShowMessage "Semester rows refreshed. Edit SubjectCount for each semester if needed.", vbInformation
End Sub

Public Sub RH_ApplySetupForm(Optional ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim counts As Object
    Dim programName As String
    Dim courseLevel As String
    Dim academicSystem As String
    Dim boardOrUniversity As String
    Dim department As String
    Dim academicYear As String
    Dim componentPlan As String
    Dim passingRule As String
    Dim yearsCount As Long
    Dim termsPerYear As Long
    Dim defaultSubjects As Long

    RH_DebugCheckpoint "ApplySetup: start"
    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    If wb Is Nothing Then Exit Sub
    If Not RH_SheetExists(wb, RH_SETUP_FORM_SHEET) Then RH_CreateSetupForm wb

    Set ws = wb.Worksheets(RH_SETUP_FORM_SHEET)
    programName = RH_DefaultText(ws.Range(RH_FORM_PROGRAM_NAME).Value, "Computer Engineering")
    courseLevel = RH_DefaultText(ws.Range(RH_FORM_COURSE_LEVEL).Value, "Diploma")
    academicSystem = RH_DefaultText(ws.Range(RH_FORM_ACADEMIC_SYSTEM).Value, "Semester")
    boardOrUniversity = RH_DefaultText(ws.Range(RH_FORM_BOARD).Value, "MSBTE / University")
    department = RH_DefaultText(ws.Range(RH_FORM_DEPARTMENT).Value, gRHDepartment)
    academicYear = RH_DefaultText(ws.Range(RH_FORM_ACADEMIC_YEAR).Value, gRHAcademicYear)
    yearsCount = RH_FormLong(ws.Range(RH_FORM_YEARS).Value, 3, 1, 10)
    termsPerYear = RH_FormLong(ws.Range(RH_FORM_TERMS_PER_YEAR).Value, 2, 1, 4)
    defaultSubjects = RH_FormLong(ws.Range(RH_FORM_DEFAULT_SUBJECTS).Value, 6, 1, 20)
    componentPlan = RH_DefaultText(ws.Range(RH_FORM_COMPONENT_PLAN).Value, "TH-ESE:70,TH-PA:30")
    passingRule = RH_DefaultText(ws.Range(RH_FORM_PASSING_RULE).Value, "40% overall or component pass marks")

    Set counts = RH_ReadTermSubjectCounts(wb, yearsCount, termsPerYear, defaultSubjects)
    RH_DebugCheckpoint "ApplySetup: form read"
    gRHDepartment = department
    gRHAcademicYear = academicYear

    RH_CreateSetupSheetsFromCounts wb, programName, courseLevel, academicSystem, boardOrUniversity, _
                                    department, academicYear, yearsCount, termsPerYear, counts, _
                                    componentPlan, passingRule, True
    RH_DebugCheckpoint "ApplySetup: setup sheets created"
    RH_ValidateSetup wb
    RH_DebugCheckpoint "ApplySetup: validated"
    wb.Worksheets(RH_SETUP_SHEET).Activate
    RH_ShowMessage "Setup applied. Subject, teacher, component, import, and manual paste tables are ready.", vbInformation
    RH_DebugCheckpoint "ApplySetup: done"
End Sub

Public Sub RH_CreateSetupSheets(ByVal wb As Workbook, ByVal programName As String, ByVal courseLevel As String, _
                                ByVal yearsCount As Long, ByVal termsPerYear As Long, _
                                ByVal defaultSubjects As Long, ByVal resetSetup As Boolean)
    Dim counts As Object

    Set counts = RH_CreateSubjectCountMap(yearsCount, termsPerYear, defaultSubjects)
    RH_CreateSetupSheetsFromCounts wb, programName, courseLevel, "Semester", "MSBTE / University", _
                                    gRHDepartment, gRHAcademicYear, yearsCount, termsPerYear, counts, _
                                    "TH-ESE:70,TH-PA:30", "40% overall or component pass marks", resetSetup
End Sub

Public Sub RH_CreateManualImportSheet(Optional ByVal wb As Workbook)
    Dim manualSheet As Worksheet
    Dim manualTable As ListObject

    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    RH_PrepareResultHubWorkbook wb, False
    Set manualSheet = RH_GetOrCreateSheet(wb, RH_MANUAL_IMPORT_SHEET)
    RH_DeleteTables manualSheet
    manualSheet.Cells.Clear
    manualSheet.Range("A1").Value = "Manual Import / Paste Data"
    manualSheet.Range("A2").Value = "Paste normalized marks into this table, then use Result Hub > Import Data > Manual Paste Table."
    Set manualTable = RH_EnsureTable(manualSheet, RH_TABLE_MANUAL_MARKS, RH_DefaultHeaders(RH_TABLE_MANUAL_MARKS), "A4")
    RH_FormatManualImportSheet manualSheet
    manualSheet.Activate
End Sub

Public Sub RH_BuildInputTemplate(Optional ByVal wb As Workbook)
    Dim yearValue As String
    Dim termValue As String

    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    RH_CreateSetupSheets wb, "Computer Engineering", "Diploma", 3, 2, 6, False

    yearValue = InputBox("Enter year number for template:", RH_ADDIN_NAME, "1")
    If Len(Trim$(yearValue)) = 0 Then Exit Sub
    termValue = InputBox("Enter term/semester number for template:", RH_ADDIN_NAME, gRHSemester)
    If Len(Trim$(termValue)) = 0 Then Exit Sub

    RH_BuildInputTemplateForTerm wb, yearValue, termValue, "RH Input Template"
    wb.Worksheets("RH Input Template").Activate
End Sub

Public Sub RH_BuildAllInputTemplates(Optional ByVal wb As Workbook)
    Dim termsTable As ListObject
    Dim row As ListRow
    Dim yearValue As String
    Dim termValue As String
    Dim countBuilt As Long

    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    If RH_GetTable(wb, RH_TABLE_TERMS) Is Nothing Then RH_ApplySetupForm wb

    Set termsTable = RH_GetTable(wb, RH_TABLE_TERMS)
    If termsTable Is Nothing Then Exit Sub
    If termsTable.DataBodyRange Is Nothing Then Exit Sub

    For Each row In termsTable.ListRows
        If RH_ToBoolean(row.Range.Cells(1, RH_TableColumnIndex(termsTable, "IsActive")).Value) Then
            yearValue = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(termsTable, "YearNo")).Value)
            termValue = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(termsTable, "TermNo")).Value)
            RH_BuildInputTemplateForTerm wb, yearValue, termValue, "RH_Template_Y" & yearValue & "_T" & termValue
            countBuilt = countBuilt + 1
        End If
    Next row

    RH_ShowMessage "Input templates built: " & countBuilt, vbInformation
End Sub

Public Sub RH_ValidateSetup(Optional ByVal wb As Workbook)
    Dim termsTable As ListObject
    Dim subjectsTable As ListObject
    Dim teachersTable As ListObject
    Dim componentsTable As ListObject
    Dim subjectCodes As Object
    Dim teacherNames As Object
    Dim termSubjectCounts As Object
    Dim row As ListRow
    Dim code As String
    Dim teacherName As String
    Dim termKey As String
    Dim expectedSubjects As Long
    Dim actualSubjects As Long
    Dim issueCount As Long
    Dim warningCount As Long

    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    RH_ClearValidationLog wb

    Set termsTable = RH_GetTable(wb, RH_TABLE_TERMS)
    Set subjectsTable = RH_GetTable(wb, RH_TABLE_SUBJECTS)
    Set teachersTable = RH_GetTable(wb, RH_TABLE_TEACHERS)
    Set componentsTable = RH_GetTable(wb, RH_TABLE_COMPONENTS)
    Set subjectCodes = CreateObject("Scripting.Dictionary")
    Set teacherNames = CreateObject("Scripting.Dictionary")
    Set termSubjectCounts = CreateObject("Scripting.Dictionary")

    If termsTable Is Nothing Then
        RH_LogSetupIssue wb, "Error", "Setup", "Terms table is missing.", issueCount, warningCount
    End If
    If subjectsTable Is Nothing Then
        RH_LogSetupIssue wb, "Error", "Setup", "Subjects table is missing.", issueCount, warningCount
    End If
    If teachersTable Is Nothing Then
        RH_LogSetupIssue wb, "Warning", "Setup", "Teachers table is missing.", issueCount, warningCount
    ElseIf Not teachersTable.DataBodyRange Is Nothing Then
        For Each row In teachersTable.ListRows
            teacherName = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(teachersTable, "TeacherName")).Value)
            If Len(teacherName) > 0 Then teacherNames(UCase$(teacherName)) = True
        Next row
    End If
    If componentsTable Is Nothing Then
        RH_LogSetupIssue wb, "Warning", "Setup", "Components table is missing.", issueCount, warningCount
    End If

    If Not subjectsTable Is Nothing Then
        If Not subjectsTable.DataBodyRange Is Nothing Then
            For Each row In subjectsTable.ListRows
                If RH_ToBoolean(row.Range.Cells(1, RH_TableColumnIndex(subjectsTable, "IsActive")).Value) Then
                    termKey = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjectsTable, "TermNo")).Value)
                    If Not termSubjectCounts.Exists(termKey) Then termSubjectCounts(termKey) = 0
                    termSubjectCounts(termKey) = CLng(termSubjectCounts(termKey)) + 1

                    code = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjectsTable, "SubjectCode")).Value)
                    teacherName = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjectsTable, "TeacherName")).Value)
                    If Len(code) = 0 Then
                        RH_LogSetupIssue wb, "Error", "Subjects", "An active subject has a blank SubjectCode.", issueCount, warningCount
                    ElseIf subjectCodes.Exists(UCase$(code)) Then
                        RH_LogSetupIssue wb, "Error", "Subjects", "Duplicate SubjectCode found: " & code, issueCount, warningCount
                    Else
                        subjectCodes(UCase$(code)) = True
                    End If

                    If Len(RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjectsTable, "SubjectName")).Value)) = 0 Then
                        RH_LogSetupIssue wb, "Warning", "Subjects", "Subject name is missing for " & code, issueCount, warningCount
                    End If
                    If Len(teacherName) = 0 Then
                        RH_LogSetupIssue wb, "Warning", "Teachers", "Teacher name is missing for " & code, issueCount, warningCount
                    ElseIf teacherNames.Count > 0 Then
                        If Not teacherNames.Exists(UCase$(teacherName)) Then
                            RH_LogSetupIssue wb, "Warning", "Teachers", "Teacher '" & teacherName & "' is assigned to " & code & " but not listed in Teachers.", issueCount, warningCount
                        End If
                    End If
                    If Len(RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjectsTable, "ComponentPlan")).Value)) = 0 Then
                        RH_LogSetupIssue wb, "Warning", "Components", "ComponentPlan is missing for " & code, issueCount, warningCount
                    End If
                End If
            Next row
        End If
    End If

    If Not termsTable Is Nothing Then
        If Not termsTable.DataBodyRange Is Nothing Then
            For Each row In termsTable.ListRows
                If RH_ToBoolean(row.Range.Cells(1, RH_TableColumnIndex(termsTable, "IsActive")).Value) Then
                    termKey = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(termsTable, "TermNo")).Value)
                    expectedSubjects = CLng(Val(row.Range.Cells(1, RH_TableColumnIndex(termsTable, "ExpectedSubjects")).Value))
                    If termSubjectCounts.Exists(termKey) Then
                        actualSubjects = CLng(termSubjectCounts(termKey))
                    Else
                        actualSubjects = 0
                    End If
                    If expectedSubjects <> actualSubjects Then
                        RH_LogSetupIssue wb, "Warning", "Terms", "Term " & termKey & " expects " & expectedSubjects & " subjects but has " & actualSubjects & ".", issueCount, warningCount
                    End If
                End If
            Next row
        End If
    End If

    If issueCount = 0 And warningCount = 0 Then
        RH_LogMessage wb, "Info", "Setup", "Setup validation passed.", "", "", 0, 0
    End If
    RH_ShowMessage "Setup validation complete. Errors: " & issueCount & ", warnings: " & warningCount & ".", vbInformation
End Sub

Public Function RH_SubjectNameFromSetup(ByVal wb As Workbook, ByVal subjectCode As String, Optional ByVal fallback As String = "") As String
    Dim subjects As ListObject
    Dim row As ListRow
    Dim codeCol As Long
    Dim nameCol As Long

    Set subjects = RH_GetTable(wb, RH_TABLE_SUBJECTS)
    If subjects Is Nothing Then
        RH_SubjectNameFromSetup = IIf(Len(fallback) > 0, fallback, subjectCode)
        Exit Function
    End If
    If subjects.DataBodyRange Is Nothing Then
        RH_SubjectNameFromSetup = IIf(Len(fallback) > 0, fallback, subjectCode)
        Exit Function
    End If

    codeCol = RH_TableColumnIndex(subjects, "SubjectCode")
    nameCol = RH_TableColumnIndex(subjects, "SubjectName")
    For Each row In subjects.ListRows
        If StrComp(RH_CleanText(row.Range.Cells(1, codeCol).Value), subjectCode, vbTextCompare) = 0 Then
            RH_SubjectNameFromSetup = RH_CleanText(row.Range.Cells(1, nameCol).Value)
            If Len(RH_SubjectNameFromSetup) = 0 Then RH_SubjectNameFromSetup = subjectCode
            Exit Function
        End If
    Next row

    RH_SubjectNameFromSetup = IIf(Len(fallback) > 0, fallback, subjectCode)
End Function

Public Function RH_TeacherFromSetup(ByVal wb As Workbook, ByVal subjectCode As String) As String
    Dim subjects As ListObject
    Dim row As ListRow
    Dim codeCol As Long
    Dim teacherCol As Long

    Set subjects = RH_GetTable(wb, RH_TABLE_SUBJECTS)
    If subjects Is Nothing Then Exit Function
    If subjects.DataBodyRange Is Nothing Then Exit Function

    codeCol = RH_TableColumnIndex(subjects, "SubjectCode")
    teacherCol = RH_TableColumnIndex(subjects, "TeacherName")
    For Each row In subjects.ListRows
        If StrComp(RH_CleanText(row.Range.Cells(1, codeCol).Value), subjectCode, vbTextCompare) = 0 Then
            RH_TeacherFromSetup = RH_CleanText(row.Range.Cells(1, teacherCol).Value)
            Exit Function
        End If
    Next row
End Function

Private Sub RH_CreateSetupSheetsFromCounts(ByVal wb As Workbook, ByVal programName As String, ByVal courseLevel As String, _
                                           ByVal academicSystem As String, ByVal boardOrUniversity As String, _
                                           ByVal department As String, ByVal academicYear As String, _
                                           ByVal yearsCount As Long, ByVal termsPerYear As Long, ByVal subjectCounts As Object, _
                                           ByVal componentPlan As String, ByVal passingRule As String, ByVal resetSetup As Boolean)
    Dim setupSheet As Worksheet
    Dim manualSheet As Worksheet
    Dim programTable As ListObject
    Dim termsTable As ListObject
    Dim subjectsTable As ListObject
    Dim teachersTable As ListObject
    Dim componentsTable As ListObject
    Dim importSourcesTable As ListObject
    Dim manualTable As ListObject
    Dim programStartRow As Long
    Dim termsStartRow As Long
    Dim subjectsStartRow As Long
    Dim teachersStartRow As Long
    Dim componentsStartRow As Long
    Dim importStartRow As Long
    Dim totalSubjects As Long
    Dim componentCount As Long
    Dim teacherRows As Collection
    Dim componentRows As Collection

    RH_DebugCheckpoint "SetupSheets: start"
    RH_PrepareResultHubWorkbook wb, False
    RH_DebugCheckpoint "SetupSheets: prepared"

    Set setupSheet = RH_GetOrCreateSheet(wb, RH_SETUP_SHEET)
    Set manualSheet = RH_GetOrCreateSheet(wb, RH_MANUAL_IMPORT_SHEET)
    RH_DebugCheckpoint "SetupSheets: sheets ready"

    If resetSetup Then
        RH_DeleteTables setupSheet
        setupSheet.Cells.Clear
        RH_DeleteTables manualSheet
        manualSheet.Cells.Clear
    End If
    RH_DebugCheckpoint "SetupSheets: reset done"

    totalSubjects = RH_TotalSubjectsInCounts(yearsCount, termsPerYear, subjectCounts)
    componentCount = RH_ComponentCountFromPlan(componentPlan)
    programStartRow = 6
    termsStartRow = programStartRow + 14
    subjectsStartRow = termsStartRow + (yearsCount * termsPerYear) + 5
    teachersStartRow = subjectsStartRow + totalSubjects + 5
    componentsStartRow = teachersStartRow + totalSubjects + 5
    importStartRow = componentsStartRow + (totalSubjects * componentCount) + 5

    RH_DrawSetupSheetHeader setupSheet, programName, academicSystem, boardOrUniversity
    RH_DrawSetupSectionLabel setupSheet, programStartRow - 1, "Program"
    RH_DrawSetupSectionLabel setupSheet, termsStartRow - 1, "Terms"
    RH_DrawSetupSectionLabel setupSheet, subjectsStartRow - 1, "Subjects"
    RH_DrawSetupSectionLabel setupSheet, teachersStartRow - 1, "Teachers"
    RH_DrawSetupSectionLabel setupSheet, componentsStartRow - 1, "Components"
    RH_DrawSetupSectionLabel setupSheet, importStartRow - 1, "Import Sources"
    RH_DebugCheckpoint "SetupSheets: header drawn"

    Set programTable = RH_EnsureTable(setupSheet, RH_TABLE_PROGRAM, RH_DefaultHeaders(RH_TABLE_PROGRAM), "A" & programStartRow)
    If resetSetup Or RH_TableIsEmpty(programTable) Then
        RH_ClearTable programTable
        RH_WriteProgramDefaults programTable, programName, courseLevel, academicSystem, boardOrUniversity, _
                                department, academicYear, yearsCount, termsPerYear, componentPlan, passingRule
    End If
    RH_DebugCheckpoint "SetupSheets: program defaults written"

    Set termsTable = RH_EnsureTable(setupSheet, RH_TABLE_TERMS, RH_DefaultHeaders(RH_TABLE_TERMS), "A" & termsStartRow)
    If resetSetup Or RH_TableIsEmpty(termsTable) Then
        RH_ClearTable termsTable
        RH_WriteTermDefaults termsTable, yearsCount, termsPerYear, subjectCounts, academicSystem
    End If
    RH_DebugCheckpoint "SetupSheets: term defaults written"

    Set teacherRows = New Collection
    Set componentRows = New Collection
    Set subjectsTable = RH_EnsureTable(setupSheet, RH_TABLE_SUBJECTS, RH_DefaultHeaders(RH_TABLE_SUBJECTS), "A" & subjectsStartRow)
    If resetSetup Or RH_TableIsEmpty(subjectsTable) Then
        RH_ClearTable subjectsTable
        RH_WriteSubjectDefaultsToCollections subjectsTable, teacherRows, componentRows, yearsCount, termsPerYear, subjectCounts, _
                                             componentPlan, passingRule, department
    End If
    RH_DebugCheckpoint "SetupSheets: subject defaults written"

    Set teachersTable = RH_EnsureTable(setupSheet, RH_TABLE_TEACHERS, RH_DefaultHeaders(RH_TABLE_TEACHERS), "A" & teachersStartRow)
    If resetSetup Or RH_TableIsEmpty(teachersTable) Then
        RH_ClearTable teachersTable
        RH_AppendRows teachersTable, teacherRows
    End If
    RH_DebugCheckpoint "SetupSheets: teacher defaults written"

    Set componentsTable = RH_EnsureTable(setupSheet, RH_TABLE_COMPONENTS, RH_DefaultHeaders(RH_TABLE_COMPONENTS), "A" & componentsStartRow)
    If resetSetup Or RH_TableIsEmpty(componentsTable) Then
        RH_ClearTable componentsTable
        RH_AppendRows componentsTable, componentRows
    End If
    RH_DebugCheckpoint "SetupSheets: component defaults written"

    Set importSourcesTable = RH_EnsureTable(setupSheet, RH_TABLE_IMPORT_SOURCES, RH_DefaultHeaders(RH_TABLE_IMPORT_SOURCES), "A" & importStartRow)
    If resetSetup Or RH_TableIsEmpty(importSourcesTable) Then
        RH_ClearTable importSourcesTable
        RH_WriteImportSourceDefaults importSourcesTable
    End If
    RH_DebugCheckpoint "SetupSheets: import defaults written"

    RH_SetConfigValue wb, "CourseLevel", courseLevel
    RH_SetConfigValue wb, "CourseName", programName
    RH_SetConfigValue wb, "CourseYears", CStr(yearsCount)
    RH_SetConfigValue wb, "TermsPerYear", CStr(termsPerYear)
    RH_SetConfigValue wb, "AcademicSystem", academicSystem
    RH_SetConfigValue wb, "BoardOrUniversity", boardOrUniversity
    RH_SetConfigValue wb, "Department", department
    RH_SetConfigValue wb, "AcademicYear", academicYear
    RH_DebugCheckpoint "SetupSheets: config defaults written"
    RH_DebugCheckpoint "SetupSheets: defaults written"

    manualSheet.Range("A1").Value = "Manual Import / Paste Data"
    manualSheet.Range("A2").Value = "Paste normalized marks into this table, then use Result Hub > Import Data > Manual Paste Table."
    Set manualTable = RH_EnsureTable(manualSheet, RH_TABLE_MANUAL_MARKS, RH_DefaultHeaders(RH_TABLE_MANUAL_MARKS), "A4")
    If resetSetup Then RH_ClearTable manualTable
    RH_DebugCheckpoint "SetupSheets: manual ready"

    RH_FormatSetupSheet setupSheet
    RH_FormatManualImportSheet manualSheet
    RH_DebugCheckpoint "SetupSheets: done"
End Sub

Private Sub RH_DrawSetupForm(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Result Hub Setup Form"
    ws.Range("A2").Value = "Configure the course once, including per-semester subject counts. Apply Setup will create all structured setup tables."
    ws.Range("A4:B4").Value = Array("Program Details", "")
    ws.Range("D4:E4").Value = Array("Course Structure", "")
    ws.Range("G4:H4").Value = Array("Actions", "")

    ws.Range("A5:A10").Value = Application.Transpose(Array("Program Name", "Course Level", "Academic System", "Board / University", "Department", "Academic Year"))
    ws.Range("D5:D9").Value = Application.Transpose(Array("Course Years", "Terms Per Year", "Default Subjects", "Default Components", "Passing Rule"))

    ws.Range(RH_FORM_PROGRAM_NAME).Value = "Computer Engineering"
    ws.Range(RH_FORM_COURSE_LEVEL).Value = "Diploma"
    ws.Range(RH_FORM_ACADEMIC_SYSTEM).Value = "Semester"
    ws.Range(RH_FORM_BOARD).Value = "MSBTE / University"
    ws.Range(RH_FORM_DEPARTMENT).Value = gRHDepartment
    ws.Range(RH_FORM_ACADEMIC_YEAR).Value = gRHAcademicYear
    ws.Range(RH_FORM_YEARS).Value = 3
    ws.Range(RH_FORM_TERMS_PER_YEAR).Value = 2
    ws.Range(RH_FORM_DEFAULT_SUBJECTS).Value = 6
    ws.Range(RH_FORM_COMPONENT_PLAN).Value = "TH-ESE:70,TH-PA:30"
    ws.Range(RH_FORM_PASSING_RULE).Value = "40% overall or component pass marks"

    ws.Range("A13").Value = "Semester Subject Counts"
    ws.Range("A14").Value = "Change SubjectCount for each semester before applying setup. Use Refresh Rows after changing Course Years or Terms Per Year."
    RH_AddValidationList ws.Range(RH_FORM_COURSE_LEVEL), "Diploma,Degree,PG,Certificate"
    RH_AddValidationList ws.Range(RH_FORM_ACADEMIC_SYSTEM), "Semester,Yearly,Trimester,CBCS,Credit-Based"
End Sub

Private Sub RH_AddSetupFormButtons(ByVal ws As Worksheet)
    Dim i As Long

    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 14) = "RH_FormButton_" Then ws.Shapes(i).Delete
    Next i

    RH_AddFormButton ws, "RH_FormButton_Apply", "Apply Setup", "RH_ApplySetupForm", ws.Range("G5"), RGB(31, 91, 72)
    RH_AddFormButton ws, "RH_FormButton_Refresh", "Refresh Rows", "RH_RefreshTermSubjectRows", ws.Range("G7"), RGB(45, 89, 150)
    RH_AddFormButton ws, "RH_FormButton_Validate", "Validate Setup", "RH_ValidateSetup", ws.Range("G9"), RGB(112, 78, 46)
    RH_AddFormButton ws, "RH_FormButton_Templates", "Build Templates", "RH_BuildAllInputTemplates", ws.Range("G11"), RGB(98, 70, 130)
End Sub

Private Sub RH_AddFormButton(ByVal ws As Worksheet, ByVal shapeName As String, ByVal caption As String, _
                             ByVal macroName As String, ByVal anchor As Range, ByVal fillColor As Long)
    Dim shape As Shape

    Set shape = ws.Shapes.AddShape(msoShapeRoundedRectangle, anchor.Left, anchor.Top, 118, 28)
    shape.Name = shapeName
    shape.OnAction = macroName
    shape.Fill.ForeColor.RGB = fillColor
    shape.Line.ForeColor.RGB = fillColor
    shape.TextFrame.Characters.Text = caption
    shape.TextFrame.HorizontalAlignment = xlHAlignCenter
    shape.TextFrame.VerticalAlignment = xlVAlignCenter
    shape.TextFrame.Characters.Font.Color = vbWhite
    shape.TextFrame.Characters.Font.Bold = True
    shape.TextFrame.Characters.Font.Size = 9
End Sub

Private Sub RH_FormatSetupForm(ByVal ws As Worksheet)
    Dim inputRange As Range

    Set inputRange = Union(ws.Range("B5:B10"), ws.Range("E5:E9"))
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(31, 91, 72)

    With ws.Range("A1:H1")
        .Interior.Color = RGB(24, 58, 74)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 18
        .RowHeight = 30
    End With
    With ws.Range("A2:H2")
        .Interior.Color = RGB(235, 241, 245)
        .Font.Color = RGB(50, 50, 50)
        .WrapText = True
        .RowHeight = 34
    End With
    With ws.Range("A4:B4,D4:E4,G4:H4,A13:H13")
        .Interior.Color = RGB(218, 232, 226)
        .Font.Bold = True
        .Font.Color = RGB(24, 58, 74)
    End With
    ws.Range("A5:A10,D5:D9").Font.Bold = True
    inputRange.Interior.Color = RGB(255, 250, 218)
    inputRange.Borders.LineStyle = xlContinuous
    inputRange.Borders.Color = RGB(190, 190, 190)
    ws.Range("A14:H14").Interior.Color = RGB(245, 247, 249)
    ws.Range("A14:H14").WrapText = True
    ws.Range("A14:H14").Font.Color = RGB(80, 80, 80)
    ws.Range("A:A").ColumnWidth = 18
    ws.Range("B:B").ColumnWidth = 24
    ws.Range("C:C").ColumnWidth = 4
    ws.Range("D:D").ColumnWidth = 18
    ws.Range("E:E").ColumnWidth = 32
    ws.Range("F:F").ColumnWidth = 4
    ws.Range("G:H").ColumnWidth = 18
    ws.Range("A15:D40").HorizontalAlignment = xlCenter
    ws.Range("C15:C40").HorizontalAlignment = xlLeft
    ws.Range("A1:H40").VerticalAlignment = xlVAlignCenter
End Sub

Private Sub RH_FormatSetupSheet(ByVal ws As Worksheet)
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(45, 89, 150)
    With ws.Range("A1:N1")
        .Interior.Color = RGB(24, 58, 74)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 18
        .RowHeight = 30
    End With
    With ws.Range("A2:N3")
        .Interior.Color = RGB(235, 241, 245)
        .Font.Color = RGB(55, 55, 55)
        .WrapText = True
    End With
    ws.Range("A:A").ColumnWidth = 14
    ws.Range("B:B").ColumnWidth = 18
    ws.Range("C:C").ColumnWidth = 34
    ws.Range("D:J").ColumnWidth = 15
    ws.Range("A2:N3").RowHeight = 24
End Sub

Private Sub RH_FormatManualImportSheet(ByVal ws As Worksheet)
    ws.Cells.Font.Name = "Calibri"
    ws.Tab.Color = RGB(31, 91, 72)
    With ws.Range("A1:O1")
        .Interior.Color = RGB(24, 58, 74)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 16
        .RowHeight = 28
    End With
    With ws.Range("A2:O2")
        .Interior.Color = RGB(235, 241, 245)
        .WrapText = True
    End With
    ws.Range("A:O").ColumnWidth = 16
End Sub

Private Sub RH_DrawSetupSheetHeader(ByVal ws As Worksheet, ByVal programName As String, _
                                    ByVal academicSystem As String, ByVal boardOrUniversity As String)
    ws.Range("A1").Value = "Result Hub Setup"
    ws.Range("A2").Value = "Program: " & programName & " | System: " & academicSystem & " | Authority: " & boardOrUniversity
    ws.Range("A3").Value = "Edit tables below any time. Re-run Validate Setup before importing large result data."
End Sub

Private Sub RH_DrawSetupSectionLabel(ByVal ws As Worksheet, ByVal rowNumber As Long, ByVal caption As String)
    With ws.Range("A" & rowNumber & ":J" & rowNumber)
        .Value = vbNullString
        .Cells(1, 1).Value = caption
        .Interior.Color = RGB(218, 232, 226)
        .Font.Bold = True
        .Font.Color = RGB(24, 58, 74)
    End With
End Sub

Private Sub RH_WriteTermSubjectCountRows(ByVal countsTable As ListObject, ByVal yearsCount As Long, _
                                         ByVal termsPerYear As Long, ByVal defaultSubjects As Long)
    Dim y As Long
    Dim t As Long
    Dim absoluteTerm As Long

    For y = 1 To yearsCount
        For t = 1 To termsPerYear
            absoluteTerm = (y - 1) * termsPerYear + t
            RH_AppendRow countsTable, Array(y, absoluteTerm, "Year " & y & " - Semester " & absoluteTerm, defaultSubjects)
        Next t
    Next y
End Sub

Private Function RH_ReadTermSubjectCounts(ByVal wb As Workbook, ByVal yearsCount As Long, _
                                          ByVal termsPerYear As Long, ByVal defaultSubjects As Long) As Object
    Dim counts As Object
    Dim countsTable As ListObject
    Dim row As ListRow
    Dim termNo As Long
    Dim subjectCount As Long

    Set counts = RH_CreateSubjectCountMap(yearsCount, termsPerYear, defaultSubjects)
    Set countsTable = RH_GetTable(wb, RH_TABLE_TERM_SUBJECT_COUNTS)
    If countsTable Is Nothing Then
        Set RH_ReadTermSubjectCounts = counts
        Exit Function
    End If
    If countsTable.DataBodyRange Is Nothing Then
        Set RH_ReadTermSubjectCounts = counts
        Exit Function
    End If

    For Each row In countsTable.ListRows
        termNo = CLng(Val(row.Range.Cells(1, RH_TableColumnIndex(countsTable, "TermNo")).Value))
        subjectCount = CLng(Val(row.Range.Cells(1, RH_TableColumnIndex(countsTable, "SubjectCount")).Value))
        If termNo > 0 And subjectCount > 0 Then counts(CStr(termNo)) = subjectCount
    Next row

    Set RH_ReadTermSubjectCounts = counts
End Function

Private Function RH_CreateSubjectCountMap(ByVal yearsCount As Long, ByVal termsPerYear As Long, _
                                          ByVal defaultSubjects As Long) As Object
    Dim counts As Object
    Dim y As Long
    Dim t As Long
    Dim absoluteTerm As Long

    Set counts = CreateObject("Scripting.Dictionary")
    For y = 1 To yearsCount
        For t = 1 To termsPerYear
            absoluteTerm = (y - 1) * termsPerYear + t
            counts(CStr(absoluteTerm)) = defaultSubjects
        Next t
    Next y

    Set RH_CreateSubjectCountMap = counts
End Function

Private Function RH_CountForTerm(ByVal subjectCounts As Object, ByVal termNo As Long, ByVal fallback As Long) As Long
    If Not subjectCounts Is Nothing Then
        If subjectCounts.Exists(CStr(termNo)) Then
            RH_CountForTerm = CLng(subjectCounts(CStr(termNo)))
            Exit Function
        End If
    End If
    RH_CountForTerm = fallback
End Function

Private Function RH_TotalSubjectsInCounts(ByVal yearsCount As Long, ByVal termsPerYear As Long, ByVal subjectCounts As Object) As Long
    Dim y As Long
    Dim t As Long
    Dim absoluteTerm As Long

    For y = 1 To yearsCount
        For t = 1 To termsPerYear
            absoluteTerm = (y - 1) * termsPerYear + t
            RH_TotalSubjectsInCounts = RH_TotalSubjectsInCounts + RH_CountForTerm(subjectCounts, absoluteTerm, 6)
        Next t
    Next y
End Function

Private Function RH_ComponentCountFromPlan(ByVal componentPlan As String) As Long
    If Len(Trim$(componentPlan)) = 0 Then componentPlan = "TH-ESE:70,TH-PA:30"
    RH_ComponentCountFromPlan = UBound(Split(componentPlan, ",")) + 1
    If RH_ComponentCountFromPlan <= 0 Then RH_ComponentCountFromPlan = 1
End Function

Private Sub RH_WriteProgramDefaults(ByVal programTable As ListObject, ByVal programName As String, _
                                    ByVal courseLevel As String, ByVal academicSystem As String, _
                                    ByVal boardOrUniversity As String, ByVal department As String, _
                                    ByVal academicYear As String, ByVal yearsCount As Long, _
                                    ByVal termsPerYear As Long, ByVal componentPlan As String, _
                                    ByVal passingRule As String)
    RH_AppendRow programTable, Array("CourseName", programName, "Name of diploma, degree, or program.")
    RH_AppendRow programTable, Array("CourseLevel", courseLevel, "Diploma, Degree, PG, Certificate, etc.")
    RH_AppendRow programTable, Array("AcademicSystem", academicSystem, "Semester, yearly, trimester, CBCS, or credit-based.")
    RH_AppendRow programTable, Array("BoardOrUniversity", boardOrUniversity, "Exam authority or university name.")
    RH_AppendRow programTable, Array("Department", department, "Department code/name used in analysis.")
    RH_AppendRow programTable, Array("AcademicYear", academicYear, "Default academic year for imports.")
    RH_AppendRow programTable, Array("CourseYears", yearsCount, "Total academic years.")
    RH_AppendRow programTable, Array("TermsPerYear", termsPerYear, "Semesters/terms per academic year.")
    RH_AppendRow programTable, Array("DefaultComponentPlan", componentPlan, "Used when generating subject/component rows.")
    RH_AppendRow programTable, Array("DefaultPassingRule", passingRule, "Used in generated subject rows.")
End Sub

Private Sub RH_WriteTermDefaults(ByVal termsTable As ListObject, ByVal yearsCount As Long, _
                                 ByVal termsPerYear As Long, ByVal subjectCounts As Object, _
                                 ByVal academicSystem As String)
    Dim y As Long
    Dim t As Long
    Dim absoluteTerm As Long
    Dim subjectCount As Long
    Dim labelKind As String

    labelKind = "Term"
    If InStr(1, academicSystem, "Semester", vbTextCompare) > 0 Then labelKind = "Semester"

    For y = 1 To yearsCount
        For t = 1 To termsPerYear
            absoluteTerm = (y - 1) * termsPerYear + t
            subjectCount = RH_CountForTerm(subjectCounts, absoluteTerm, 6)
            RH_AppendRow termsTable, Array(y, absoluteTerm, "Year " & y & " - " & labelKind & " " & absoluteTerm, academicSystem, subjectCount, True)
        Next t
    Next y
End Sub

Private Sub RH_WriteSubjectDefaults(ByVal subjectsTable As ListObject, ByVal teachersTable As ListObject, _
                                    ByVal componentsTable As ListObject, ByVal yearsCount As Long, _
                                    ByVal termsPerYear As Long, ByVal subjectCounts As Object, _
                                    ByVal componentPlan As String, ByVal passingRule As String, _
                                    ByVal department As String)
    Dim y As Long
    Dim t As Long
    Dim s As Long
    Dim absoluteTerm As Long
    Dim subjectCount As Long
    Dim subjectCode As String
    Dim subjectName As String
    Dim teacherName As String
    Dim teacherSubjects As Object
    Dim teacherKey As Variant

    Set teacherSubjects = CreateObject("Scripting.Dictionary")
    For y = 1 To yearsCount
        For t = 1 To termsPerYear
            absoluteTerm = (y - 1) * termsPerYear + t
            subjectCount = RH_CountForTerm(subjectCounts, absoluteTerm, 6)
            For s = 1 To subjectCount
                subjectCode = RH_FormatSubjectCode(y, absoluteTerm, s)
                subjectName = "Subject " & s & " (Term " & absoluteTerm & ")"
                teacherName = "Teacher T" & absoluteTerm & "-" & s
                RH_AppendRow subjectsTable, Array(y, absoluteTerm, subjectCode, subjectName, "Theory/Practical", _
                                                  0, teacherName, passingRule, componentPlan, True)
                RH_AppendComponentsFromPlan componentsTable, subjectCode, componentPlan
                If teacherSubjects.Exists(teacherName) Then
                    teacherSubjects(teacherName) = RH_AppendTeacherSubjectText(RH_CleanText(teacherSubjects(teacherName)), subjectCode)
                Else
                    teacherSubjects(teacherName) = RH_AppendTeacherSubjectText("", subjectCode)
                End If
            Next s
        Next t
    Next y

    For Each teacherKey In teacherSubjects.Keys
        RH_AppendRow teachersTable, Array(CStr(teacherKey), department, "", "", teacherSubjects(teacherKey), True)
    Next teacherKey
End Sub

Private Sub RH_WriteSubjectDefaultsToCollections(ByVal subjectsTable As ListObject, ByVal teacherRows As Collection, _
                                                 ByVal componentRows As Collection, ByVal yearsCount As Long, _
                                                 ByVal termsPerYear As Long, ByVal subjectCounts As Object, _
                                                 ByVal componentPlan As String, ByVal passingRule As String, _
                                                 ByVal department As String)
    Dim y As Long
    Dim t As Long
    Dim s As Long
    Dim absoluteTerm As Long
    Dim subjectCount As Long
    Dim subjectCode As String
    Dim subjectName As String
    Dim teacherName As String
    Dim teacherSubjects As Object
    Dim teacherKey As Variant

    Set teacherSubjects = CreateObject("Scripting.Dictionary")
    For y = 1 To yearsCount
        For t = 1 To termsPerYear
            absoluteTerm = (y - 1) * termsPerYear + t
            subjectCount = RH_CountForTerm(subjectCounts, absoluteTerm, 6)
            For s = 1 To subjectCount
                subjectCode = RH_FormatSubjectCode(y, absoluteTerm, s)
                subjectName = "Subject " & s & " (Term " & absoluteTerm & ")"
                teacherName = "Teacher T" & absoluteTerm & "-" & s
                RH_AppendRow subjectsTable, Array(y, absoluteTerm, subjectCode, subjectName, "Theory/Practical", _
                                                  0, teacherName, passingRule, componentPlan, True)
                RH_AddComponentRowsFromPlan componentRows, subjectCode, componentPlan
                If teacherSubjects.Exists(teacherName) Then
                    teacherSubjects(teacherName) = RH_AppendTeacherSubjectText(RH_CleanText(teacherSubjects(teacherName)), subjectCode)
                Else
                    teacherSubjects(teacherName) = RH_AppendTeacherSubjectText("", subjectCode)
                End If
            Next s
        Next t
    Next y

    For Each teacherKey In teacherSubjects.Keys
        teacherRows.Add Array(CStr(teacherKey), department, "", "", teacherSubjects(teacherKey), True)
    Next teacherKey
End Sub

Private Function RH_FormatSubjectCode(ByVal yearNo As Long, ByVal termNo As Long, ByVal subjectNo As Long) As String
    RH_FormatSubjectCode = "Y" & yearNo & "T" & Right$("0" & CStr(termNo), 2) & "S" & Right$("0" & CStr(subjectNo), 2)
End Function

Private Function RH_AppendTeacherSubjectText(ByVal existingText As String, ByVal subjectCode As String) As String
    If Len(existingText) = 0 Then
        RH_AppendTeacherSubjectText = subjectCode
    Else
        RH_AppendTeacherSubjectText = existingText & ", " & subjectCode
    End If
End Function

Private Sub RH_AppendComponentsFromPlan(ByVal componentsTable As ListObject, ByVal subjectCode As String, ByVal componentPlan As String)
    Dim parts As Variant
    Dim componentInfo As Variant
    Dim i As Long
    Dim componentName As String
    Dim maxMarks As Double
    Dim passMarks As Double

    If Len(Trim$(componentPlan)) = 0 Then componentPlan = "TH-ESE:70,TH-PA:30"
    parts = Split(componentPlan, ",")
    For i = LBound(parts) To UBound(parts)
        componentInfo = Split(CStr(parts(i)), ":")
        componentName = Trim$(CStr(componentInfo(0)))
        If UBound(componentInfo) >= 1 Then
            maxMarks = Val(componentInfo(1))
        Else
            maxMarks = 100
        End If
        If maxMarks <= 0 Then maxMarks = 100
        passMarks = Int(maxMarks * 0.4 + 0.999999)
        RH_AppendRow componentsTable, Array(subjectCode, componentName, maxMarks, passMarks, maxMarks, True)
    Next i
End Sub

Private Sub RH_AddComponentRowsFromPlan(ByVal componentRows As Collection, ByVal subjectCode As String, ByVal componentPlan As String)
    Dim parts As Variant
    Dim componentInfo As Variant
    Dim i As Long
    Dim componentName As String
    Dim maxMarks As Double
    Dim passMarks As Double

    If Len(Trim$(componentPlan)) = 0 Then componentPlan = "TH-ESE:70,TH-PA:30"
    parts = Split(componentPlan, ",")
    For i = LBound(parts) To UBound(parts)
        componentInfo = Split(CStr(parts(i)), ":")
        componentName = Trim$(CStr(componentInfo(0)))
        If UBound(componentInfo) >= 1 Then
            maxMarks = Val(componentInfo(1))
        Else
            maxMarks = 100
        End If
        If maxMarks <= 0 Then maxMarks = 100
        passMarks = Int(maxMarks * 0.4 + 0.999999)
        componentRows.Add Array(subjectCode, componentName, maxMarks, passMarks, maxMarks, True)
    Next i
End Sub

Private Sub RH_WriteImportSourceDefaults(ByVal importSourcesTable As ListObject)
    RH_AppendRow importSourcesTable, Array("Selected Files", "xlsx, xlsm, xlsb, xls, csv", "Board/ERP exports and generated class workbooks", "Use Import Data > Selected Files.")
    RH_AppendRow importSourcesTable, Array("Folder Import", "Folder containing Excel files", "Batch importing many class files", "Use Import Data > Folder.")
    RH_AppendRow importSourcesTable, Array("Active Workbook", "Open workbook sheets", "When all class sheets are already in one workbook", "Use Import Data > Active Workbook.")
    RH_AppendRow importSourcesTable, Array("Active Sheet", "Current worksheet", "Testing or importing one class sheet", "Use Import Data > Active Sheet.")
    RH_AppendRow importSourcesTable, Array("Manual Paste", "Pasted normalized table", "Copy/paste from ERP, CSV, portal, or Google Sheets", "Use Manual Paste Sheet.")
    RH_AppendRow importSourcesTable, Array("Input Template", "Generated RH input template", "Manual entry with configured subjects/components", "Use Build Input Template or Build All Templates.")
End Sub

Private Sub RH_BuildInputTemplateForTerm(ByVal wb As Workbook, ByVal yearValue As String, _
                                         ByVal termValue As String, ByVal sheetName As String)
    Dim templateSheet As Worksheet
    Dim subjects As ListObject
    Dim row As ListRow
    Dim outputCol As Long
    Dim headerRow As Long
    Dim subjectCode As String
    Dim subjectName As String
    Dim teacherName As String
    Dim componentPlan As String
    Dim components As Variant
    Dim componentInfo As Variant
    Dim i As Long

    Set templateSheet = RH_GetOrCreateSheet(wb, Left$(sheetName, 31))
    RH_DeleteTables templateSheet
    templateSheet.Cells.Clear

    Set subjects = RH_GetTable(wb, RH_TABLE_SUBJECTS)
    headerRow = 8
    templateSheet.Range("B2").Value = "Result Hub Input Template"
    templateSheet.Range("B3").Value = "Year:"
    templateSheet.Range("C3").Value = yearValue
    templateSheet.Range("E3").Value = "Term/Semester:"
    templateSheet.Range("F3").Value = termValue
    templateSheet.Range("B4").Value = "Date:"
    templateSheet.Range("C4").Value = Date
    templateSheet.Range("B" & headerRow & ":E" & headerRow).Value = Array("Roll No.", "Enrollment No.", "Name of Student", "Seat No.")
    outputCol = 6

    If Not subjects Is Nothing Then
        If Not subjects.DataBodyRange Is Nothing Then
            For Each row In subjects.ListRows
                If RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjects, "YearNo")).Value) = yearValue And _
                   RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjects, "TermNo")).Value) = termValue And _
                   RH_ToBoolean(row.Range.Cells(1, RH_TableColumnIndex(subjects, "IsActive")).Value) Then
                    subjectCode = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjects, "SubjectCode")).Value)
                    subjectName = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjects, "SubjectName")).Value)
                    teacherName = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjects, "TeacherName")).Value)
                    componentPlan = RH_CleanText(row.Range.Cells(1, RH_TableColumnIndex(subjects, "ComponentPlan")).Value)
                    If Len(componentPlan) = 0 Then componentPlan = "TH-ESE:70,TH-PA:30"
                    components = Split(componentPlan, ",")

                    For i = LBound(components) To UBound(components)
                        componentInfo = Split(CStr(components(i)), ":")
                        templateSheet.Cells(headerRow - 3, outputCol).Value = subjectCode
                        templateSheet.Cells(headerRow - 2, outputCol).Value = subjectName
                        templateSheet.Cells(headerRow - 1, outputCol).Value = teacherName & " | " & Trim$(CStr(componentInfo(0)))
                        If UBound(componentInfo) >= 1 Then
                            templateSheet.Cells(headerRow, outputCol).Value = Val(componentInfo(1))
                        Else
                            templateSheet.Cells(headerRow, outputCol).Value = 100
                        End If
                        outputCol = outputCol + 1
                    Next i
                End If
            Next row
        End If
    End If

    templateSheet.Range(templateSheet.Cells(headerRow - 3, 2), templateSheet.Cells(headerRow, outputCol - 1)).Font.Bold = True
    templateSheet.Range("B2").Font.Size = 16
    templateSheet.Range("B2").Font.Bold = True
    templateSheet.Range(templateSheet.Cells(headerRow - 3, 2), templateSheet.Cells(headerRow, outputCol - 1)).Interior.Color = RGB(235, 241, 245)
    templateSheet.Range("B:E").ColumnWidth = 18
    templateSheet.Range(templateSheet.Cells(1, 6), templateSheet.Cells(1, Application.Max(6, outputCol - 1))).EntireColumn.ColumnWidth = 13
End Sub

Private Sub RH_LogSetupIssue(ByVal wb As Workbook, ByVal severity As String, ByVal area As String, _
                             ByVal message As String, ByRef issueCount As Long, ByRef warningCount As Long)
    If StrComp(severity, "Error", vbTextCompare) = 0 Then
        issueCount = issueCount + 1
    ElseIf StrComp(severity, "Warning", vbTextCompare) = 0 Then
        warningCount = warningCount + 1
    End If
    RH_LogMessage wb, severity, area, message, "", "", 0, 0
End Sub

Private Sub RH_AddValidationList(ByVal target As Range, ByVal csvList As String)
    On Error Resume Next
    target.Validation.Delete
    target.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=csvList
    On Error GoTo 0
End Sub

Private Function RH_FormLong(ByVal value As Variant, ByVal defaultValue As Long, _
                             ByVal minValue As Long, ByVal maxValue As Long) As Long
    Dim result As Long

    result = CLng(Val(value))
    If result < minValue Then result = defaultValue
    If result > maxValue Then result = maxValue
    RH_FormLong = result
End Function

Private Function RH_DefaultText(ByVal value As Variant, ByVal defaultValue As String) As String
    RH_DefaultText = RH_CleanText(value)
    If Len(RH_DefaultText) = 0 Then RH_DefaultText = defaultValue
End Function

Private Function RH_SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    RH_SheetExists = Not ws Is Nothing
End Function

Private Sub RH_DeleteTables(ByVal ws As Worksheet)
    Dim i As Long

    For i = ws.ListObjects.Count To 1 Step -1
        ws.ListObjects(i).Delete
    Next i
End Sub

Private Function RH_TableIsEmpty(ByVal lo As ListObject) As Boolean
    If lo Is Nothing Then
        RH_TableIsEmpty = True
    Else
        RH_TableIsEmpty = lo.DataBodyRange Is Nothing
    End If
End Function
