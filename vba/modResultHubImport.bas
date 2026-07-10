Attribute VB_Name = "modResultHubImport"
Option Explicit

Private Type RHSubjectColumn
    SubjectCode As String
    SubjectName As String
    TeacherName As String
    Component As String
    MaxMarks As Double
End Type

Public Sub RH_ImportSelectedFiles(Optional ByVal targetWorkbook As Workbook)
    Dim picker As FileDialog
    Dim selectedItem As Variant
    Dim sourceWorkbook As Workbook
    Dim importedSheets As Long

    If targetWorkbook Is Nothing Then Set targetWorkbook = ActiveWorkbook

    RH_SetBusy True
    On Error GoTo CleanFail

    RH_PrepareResultHubWorkbook targetWorkbook, False

    Set picker = Application.FileDialog(msoFileDialogFilePicker)
    With picker
        .Title = "Select result workbooks to import"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Excel/CSV Files", "*.xlsx;*.xlsm;*.xls;*.xlsb;*.csv"
        If .Show <> -1 Then GoTo CleanExit
    End With

    For Each selectedItem In picker.SelectedItems
        Set sourceWorkbook = Workbooks.Open(CStr(selectedItem), ReadOnly:=True, UpdateLinks:=False)
        importedSheets = importedSheets + RH_NormalizeWorkbook(sourceWorkbook, targetWorkbook)
        sourceWorkbook.Close SaveChanges:=False
        Set sourceWorkbook = Nothing
    Next selectedItem

    RH_LogMessage targetWorkbook, "Info", "Import", "Imported " & importedSheets & " sheet(s).", targetWorkbook.Name
    RH_ShowMessage "Import complete. Sheets imported: " & importedSheets, vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    On Error Resume Next
    If Not sourceWorkbook Is Nothing Then sourceWorkbook.Close SaveChanges:=False
    RH_SetBusy False
    RH_ShowMessage "Import failed: " & Err.Description, vbExclamation
End Sub

Public Sub RH_ImportFolder(Optional ByVal targetWorkbook As Workbook)
    Dim picker As FileDialog
    Dim folderPath As String
    Dim fileName As String
    Dim sourceWorkbook As Workbook
    Dim importedSheets As Long

    If targetWorkbook Is Nothing Then Set targetWorkbook = RH_TargetWorkbook(True)

    RH_SetBusy True
    On Error GoTo CleanFail

    RH_PrepareResultHubWorkbook targetWorkbook, False
    Set picker = Application.FileDialog(msoFileDialogFolderPicker)
    picker.Title = "Select folder containing result workbooks"
    If picker.Show <> -1 Then GoTo CleanExit

    folderPath = picker.SelectedItems(1)
    If Right$(folderPath, 1) <> Application.PathSeparator Then folderPath = folderPath & Application.PathSeparator

    fileName = Dir$(folderPath & "*.xls*")
    Do While Len(fileName) > 0
        Set sourceWorkbook = Workbooks.Open(folderPath & fileName, ReadOnly:=True, UpdateLinks:=False)
        importedSheets = importedSheets + RH_NormalizeWorkbook(sourceWorkbook, targetWorkbook)
        sourceWorkbook.Close SaveChanges:=False
        Set sourceWorkbook = Nothing
        fileName = Dir$()
    Loop

    fileName = Dir$(folderPath & "*.csv")
    Do While Len(fileName) > 0
        Set sourceWorkbook = Workbooks.Open(folderPath & fileName, ReadOnly:=True, UpdateLinks:=False)
        importedSheets = importedSheets + RH_NormalizeWorkbook(sourceWorkbook, targetWorkbook)
        sourceWorkbook.Close SaveChanges:=False
        Set sourceWorkbook = Nothing
        fileName = Dir$()
    Loop

    RH_LogMessage targetWorkbook, "Info", "Import", "Folder import completed. Sheets imported: " & importedSheets, targetWorkbook.Name
    RH_ShowMessage "Folder import complete. Sheets imported: " & importedSheets, vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    On Error Resume Next
    If Not sourceWorkbook Is Nothing Then sourceWorkbook.Close SaveChanges:=False
    RH_SetBusy False
    RH_ShowMessage "Folder import failed: " & Err.Description, vbExclamation
End Sub

Public Sub RH_ImportActiveSheet(Optional ByVal targetWorkbook As Workbook)
    Dim sourceSheet As Worksheet
    Dim imported As Boolean

    If targetWorkbook Is Nothing Then Set targetWorkbook = RH_TargetWorkbook(True)
    Set sourceSheet = ActiveSheet

    RH_SetBusy True
    On Error GoTo CleanFail
    RH_PrepareResultHubWorkbook targetWorkbook, False
    imported = RH_NormalizeWorksheet(sourceSheet, targetWorkbook, sourceSheet.Parent.Name)
    RH_ShowMessage IIf(imported, "Active sheet imported.", "Active sheet could not be imported. Check RH Validation Log."), vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    RH_SetBusy False
    RH_ShowMessage "Active sheet import failed: " & Err.Description, vbExclamation
End Sub

Public Sub RH_ImportManualPaste(Optional ByVal targetWorkbook As Workbook)
    Dim manualTable As ListObject
    Dim students As ListObject
    Dim marks As ListObject
    Dim data As Variant
    Dim i As Long
    Dim studentRows As Collection
    Dim markRows As Collection
    Dim studentKey As String
    Dim academicYear As String
    Dim department As String
    Dim className As String
    Dim semester As String
    Dim rollNo As String
    Dim enrollmentNo As String
    Dim studentName As String
    Dim seatNo As String
    Dim subjectCode As String
    Dim subjectName As String
    Dim teacherName As String
    Dim component As String
    Dim maxMarks As Double
    Dim obtainedMarks As Variant
    Dim statusText As String
    Dim isFail As Boolean
    Dim isATKT As Boolean
    Dim isCondolence As Boolean

    If targetWorkbook Is Nothing Then Set targetWorkbook = RH_TargetWorkbook(True)

    RH_SetBusy True
    On Error GoTo CleanFail
    RH_PrepareResultHubWorkbook targetWorkbook, False
    RH_CreateManualImportSheet targetWorkbook

    Set manualTable = RH_GetTable(targetWorkbook, RH_TABLE_MANUAL_MARKS)
    If manualTable Is Nothing Then
        RH_ShowMessage "Manual Import table is empty. Paste rows into RH Manual Import first.", vbInformation
        GoTo CleanExit
    End If
    If manualTable.DataBodyRange Is Nothing Then
        RH_ShowMessage "Manual Import table is empty. Paste rows into RH Manual Import first.", vbInformation
        GoTo CleanExit
    End If

    Set students = RH_GetTable(targetWorkbook, RH_TABLE_STUDENTS)
    Set marks = RH_GetTable(targetWorkbook, RH_TABLE_MARKS)
    Set studentRows = New Collection
    Set markRows = New Collection
    data = manualTable.DataBodyRange.Value

    For i = 1 To UBound(data, 1)
        academicYear = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "AcademicYear")))
        department = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "Department")))
        className = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "ClassName")))
        semester = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "Semester")))
        rollNo = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "RollNo")))
        enrollmentNo = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "EnrollmentNo")))
        studentName = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "StudentName")))
        seatNo = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "SeatNo")))
        subjectCode = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "SubjectCode")))
        subjectName = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "SubjectName")))
        teacherName = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "TeacherName")))
        component = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "Component")))
        maxMarks = RH_ToDouble(data(i, RH_TableColumnIndex(manualTable, "MaxMarks")), 0)
        obtainedMarks = data(i, RH_TableColumnIndex(manualTable, "ObtainedMarks"))
        statusText = RH_CleanText(data(i, RH_TableColumnIndex(manualTable, "StatusText")))

        If Len(academicYear) = 0 Then academicYear = RH_ConfigValue(targetWorkbook, "AcademicYear", gRHAcademicYear)
        If Len(department) = 0 Then department = RH_ConfigValue(targetWorkbook, "Department", gRHDepartment)
        If Len(className) = 0 Then className = RH_ConfigValue(targetWorkbook, "ClassName", gRHClassName)
        If Len(semester) = 0 Then semester = RH_ConfigValue(targetWorkbook, "Semester", gRHSemester)
        If Len(subjectName) = 0 Then subjectName = RH_SubjectNameFromSetup(targetWorkbook, subjectCode, subjectCode)
        If Len(teacherName) = 0 Then teacherName = RH_TeacherFromSetup(targetWorkbook, subjectCode)

        If Len(studentName & rollNo & enrollmentNo & seatNo & subjectCode) > 0 Then
            studentKey = RH_BuildStudentKey(department, className, semester, rollNo, enrollmentNo, seatNo)
            studentRows.Add Array(studentKey, academicYear, department, className, semester, rollNo, enrollmentNo, studentName, seatNo, targetWorkbook.Name, RH_MANUAL_IMPORT_SHEET)

            isCondolence = RH_IsCondolence(NzText(statusText, obtainedMarks))
            isATKT = RH_IsATKT(NzText(statusText, obtainedMarks))
            isFail = RH_IsFail(NzText(statusText, obtainedMarks), maxMarks, RH_ConfigNumber(targetWorkbook, "DefaultPassPercent", 40))
            markRows.Add Array(studentKey, academicYear, department, className, semester, rollNo, enrollmentNo, studentName, _
                               subjectCode, subjectName, teacherName, component, maxMarks, obtainedMarks, statusText, _
                               Not isFail, isFail, isATKT, isCondolence, RH_MANUAL_IMPORT_SHEET, i + 4, 0)
        End If
    Next i

    RH_AppendRows students, studentRows
    RH_AppendRows marks, markRows
    RH_ShowMessage "Manual paste imported. Rows imported: " & markRows.Count, vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    RH_SetBusy False
    RH_ShowMessage "Manual paste import failed: " & Err.Description, vbExclamation
End Sub

Public Sub RH_NormalizeActiveWorkbook(Optional ByVal targetWorkbook As Workbook)
    Dim countSheets As Long

    If targetWorkbook Is Nothing Then Set targetWorkbook = ActiveWorkbook

    RH_SetBusy True
    On Error GoTo CleanFail
    RH_PrepareResultHubWorkbook targetWorkbook, False
    countSheets = RH_NormalizeWorkbook(targetWorkbook, targetWorkbook)
    RH_LogMessage targetWorkbook, "Info", "Import", "Normalized " & countSheets & " sheet(s) from active workbook.", targetWorkbook.Name
    RH_ShowMessage "Active workbook normalized. Sheets processed: " & countSheets, vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    RH_SetBusy False
    RH_ShowMessage "Normalization failed: " & Err.Description, vbExclamation
    Resume CleanExit
End Sub

Public Function RH_NormalizeWorkbook(ByVal sourceWorkbook As Workbook, ByVal targetWorkbook As Workbook) As Long
    Dim ws As Worksheet

    RH_DebugCheckpoint "NormalizeWorkbook start: " & sourceWorkbook.Name
    For Each ws In sourceWorkbook.Worksheets
        RH_DebugCheckpoint "NormalizeWorkbook sheet: " & ws.Name
        If Not RH_IsInternalSheet(ws.Name) Then
            If RH_NormalizeWorksheet(ws, targetWorkbook, sourceWorkbook.Name) Then
                RH_NormalizeWorkbook = RH_NormalizeWorkbook + 1
            End If
        End If
    Next ws
    RH_DebugCheckpoint "NormalizeWorkbook done: " & RH_NormalizeWorkbook
End Function

Public Function RH_NormalizeWorksheet(ByVal ws As Worksheet, ByVal targetWorkbook As Workbook, ByVal sourceWorkbookName As String) As Boolean
    Dim headerCell As Range
    Dim headerRow As Long
    Dim rollCol As Long
    Dim enrollmentCol As Long
    Dim nameCol As Long
    Dim seatCol As Long
    Dim firstMarkCol As Long
    Dim dataStartRow As Long
    Dim lastCol As Long
    Dim lastRow As Long
    Dim subjects() As RHSubjectColumn
    Dim r As Long
    Dim c As Long
    Dim rollNo As String
    Dim enrollmentNo As String
    Dim studentName As String
    Dim seatNo As String
    Dim studentKey As String
    Dim className As String
    Dim semester As String
    Dim department As String
    Dim academicYear As String
    Dim value As Variant
    Dim statusText As String
    Dim obtainedMarks As Variant
    Dim isFail As Boolean
    Dim isATKT As Boolean
    Dim isCondolence As Boolean
    Dim students As ListObject
    Dim marks As ListObject
    Dim studentRows As Collection
    Dim markRows As Collection

    Set headerCell = RH_FindStudentHeader(ws)
    RH_DebugCheckpoint "NormalizeWorksheet header checked: " & ws.Name
    If headerCell Is Nothing Then
        RH_LogMessage targetWorkbook, "Warning", "Import", "Skipped sheet because student headers were not found.", _
                      sourceWorkbookName, ws.Name, 0, 0
        Exit Function
    End If

    headerRow = headerCell.Row
    rollCol = headerCell.Column
    enrollmentCol = RH_FindHeaderInRow(ws, headerRow, Array("Enrollment", "Enroll"))
    nameCol = RH_FindHeaderInRow(ws, headerRow, Array("Name of Student", "Student Name", "Name"))
    seatCol = RH_FindHeaderInRow(ws, headerRow, Array("Seat"))

    If enrollmentCol = 0 Or nameCol = 0 Then
        RH_LogMessage targetWorkbook, "Error", "Import", "Required student columns are missing.", sourceWorkbookName, ws.Name, headerRow, 0
        Exit Function
    End If

    If seatCol = 0 Then seatCol = nameCol
    firstMarkCol = seatCol + 1
    lastCol = RH_LastUsedColumn(ws)
    lastRow = RH_LastUsedRow(ws)

    ReDim subjects(1 To lastCol) As RHSubjectColumn
    RH_DebugCheckpoint "NormalizeWorksheet build subjects start: " & ws.Name
    dataStartRow = RH_BuildSubjectMap(ws, targetWorkbook, headerRow, firstMarkCol, lastCol, subjects)
    RH_DebugCheckpoint "NormalizeWorksheet build subjects done: " & ws.Name
    If dataStartRow = 0 Then dataStartRow = headerRow + 1

    department = RH_ConfigValue(targetWorkbook, "Department", gRHDepartment)
    academicYear = RH_ConfigValue(targetWorkbook, "AcademicYear", gRHAcademicYear)
    className = RH_ExtractClassName(ws.Name, RH_ConfigValue(targetWorkbook, "ClassName", gRHClassName))
    semester = RH_ExtractSemester(ws, RH_ConfigValue(targetWorkbook, "Semester", gRHSemester))

    Set students = RH_GetTable(targetWorkbook, RH_TABLE_STUDENTS)
    Set marks = RH_GetTable(targetWorkbook, RH_TABLE_MARKS)
    Set studentRows = New Collection
    Set markRows = New Collection

    For r = dataStartRow To lastRow
        rollNo = RH_CleanText(ws.Cells(r, rollCol).Value)
        enrollmentNo = RH_CleanText(ws.Cells(r, enrollmentCol).Value)
        studentName = RH_CleanText(ws.Cells(r, nameCol).Value)
        seatNo = RH_CleanText(ws.Cells(r, seatCol).Value)

        If Len(rollNo & enrollmentNo & studentName & seatNo) = 0 Then
            GoTo NextStudentRow
        End If

        If RH_LooksLikeSummaryRow(rollNo & " " & enrollmentNo & " " & studentName) Then
            GoTo NextStudentRow
        End If

        studentKey = RH_BuildStudentKey(department, className, semester, rollNo, enrollmentNo, seatNo)
        studentRows.Add Array(studentKey, academicYear, department, className, semester, _
                              rollNo, enrollmentNo, studentName, seatNo, sourceWorkbookName, ws.Name)

        For c = firstMarkCol To lastCol
            If Len(subjects(c).SubjectCode) > 0 Then
                value = ws.Cells(r, c).Value
                If Len(RH_CleanText(value)) > 0 Then
                    statusText = RH_StatusText(value)
                    obtainedMarks = RH_ObtainedMarks(value)
                    isCondolence = RH_IsCondolence(value)
                    isATKT = RH_IsATKT(value)
                    isFail = RH_IsFail(value, subjects(c).MaxMarks, RH_ConfigNumber(targetWorkbook, "DefaultPassPercent", 40))

                    markRows.Add Array(studentKey, academicYear, department, className, semester, _
                                       rollNo, enrollmentNo, studentName, subjects(c).SubjectCode, _
                                       subjects(c).SubjectName, subjects(c).TeacherName, subjects(c).Component, subjects(c).MaxMarks, _
                                       obtainedMarks, statusText, Not isFail, isFail, isATKT, isCondolence, _
                                       ws.Name, r, c)
                End If
            End If
        Next c

NextStudentRow:
    Next r

    RH_DebugCheckpoint "NormalizeWorksheet rows collected: " & ws.Name & " students=" & studentRows.Count & " marks=" & markRows.Count
    RH_AppendRows students, studentRows
    RH_AppendRows marks, markRows
    RH_DebugCheckpoint "NormalizeWorksheet appended: " & ws.Name
    RH_NormalizeWorksheet = True
End Function

Private Function RH_FindStudentHeader(ByVal ws As Worksheet) As Range
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim value As String

    lastRow = RH_LastUsedRow(ws)
    lastCol = RH_LastUsedColumn(ws)

    For r = 1 To lastRow
        For c = 1 To lastCol
            value = RH_NormalizeToken(RH_EffectiveValue(ws.Cells(r, c)))
            If value Like "*ROLLNO*" Or value Like "*ROLLNUMBER*" Or value Like "*SRNO*" Or value Like "*SRNO*" Or value Like "*SRNUMBER*" Then
                Set RH_FindStudentHeader = ws.Cells(r, c)
                Exit Function
            End If
        Next c
    Next r
End Function

Private Function RH_BuildSubjectMap(ByVal ws As Worksheet, ByVal targetWorkbook As Workbook, _
                                    ByVal headerRow As Long, ByVal firstMarkCol As Long, _
                                    ByVal lastCol As Long, ByRef subjects() As RHSubjectColumn) As Long
    Dim c As Long
    Dim currentCode As String
    Dim candidateCode As String
    Dim component As String
    Dim maxMarks As Double
    Dim layoutBelowHeader As Boolean

    layoutBelowHeader = RH_RowLooksLikeComponents(ws, headerRow + 1, firstMarkCol, lastCol) And _
                        RH_RowLooksLikeMaxMarks(ws, headerRow + 2, firstMarkCol, lastCol)

    If layoutBelowHeader Then
        RH_BuildSubjectMap = headerRow + 3
    Else
        RH_BuildSubjectMap = headerRow + 1
    End If

    For c = firstMarkCol To lastCol
        If layoutBelowHeader Then
            candidateCode = RH_CleanText(RH_EffectiveValue(ws.Cells(headerRow, c)))
            component = RH_CleanText(RH_EffectiveValue(ws.Cells(headerRow + 1, c)))
            maxMarks = RH_ToDouble(RH_EffectiveValue(ws.Cells(headerRow + 2, c)), 0)
        Else
            candidateCode = RH_CleanText(RH_EffectiveValue(ws.Cells(headerRow - 2, c)))
            component = RH_CleanText(RH_EffectiveValue(ws.Cells(headerRow - 1, c)))
            maxMarks = RH_ToDouble(RH_EffectiveValue(ws.Cells(headerRow, c)), 0)
        End If

        If Len(candidateCode) > 0 And Not RH_LooksLikeComponent(candidateCode) And _
           Not RH_LooksLikeResultSection(candidateCode) And Not IsNumeric(candidateCode) Then
            currentCode = candidateCode
        End If

        If Len(currentCode) > 0 And Not RH_LooksLikeResultSection(currentCode) And (Len(component) > 0 Or maxMarks > 0) Then
            subjects(c).SubjectCode = currentCode
            subjects(c).SubjectName = RH_SubjectNameFromSetup(targetWorkbook, currentCode, currentCode)
            subjects(c).TeacherName = RH_TeacherFromSetup(targetWorkbook, currentCode)
            subjects(c).Component = component
            subjects(c).MaxMarks = maxMarks
        End If
    Next c
End Function

Private Function NzText(ByVal preferred As Variant, ByVal fallback As Variant) As Variant
    If Len(RH_CleanText(preferred)) > 0 Then
        NzText = preferred
    Else
        NzText = fallback
    End If
End Function

Private Function RH_RowLooksLikeComponents(ByVal ws As Worksheet, ByVal rowNo As Long, ByVal firstCol As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long
    Dim countComponents As Long

    If rowNo < 1 Then Exit Function
    For c = firstCol To lastCol
        If RH_LooksLikeComponent(RH_CleanText(RH_EffectiveValue(ws.Cells(rowNo, c)))) Then
            countComponents = countComponents + 1
        End If
    Next c

    RH_RowLooksLikeComponents = (countComponents >= 2)
End Function

Private Function RH_RowLooksLikeMaxMarks(ByVal ws As Worksheet, ByVal rowNo As Long, ByVal firstCol As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long
    Dim countNumbers As Long

    If rowNo < 1 Then Exit Function
    For c = firstCol To lastCol
        If IsNumeric(RH_EffectiveValue(ws.Cells(rowNo, c))) Then
            countNumbers = countNumbers + 1
        End If
    Next c

    RH_RowLooksLikeMaxMarks = (countNumbers >= 2)
End Function

Private Function RH_LooksLikeComponent(ByVal value As String) As Boolean
    Dim token As String

    token = RH_NormalizeToken(value)
    RH_LooksLikeComponent = (InStr(token, "TH") > 0 Or InStr(token, "PR") > 0 Or _
                             InStr(token, "ESE") > 0 Or InStr(token, "PA") > 0 Or _
                             InStr(token, "TW") > 0 Or InStr(token, "OR") > 0)
End Function

Private Function RH_LooksLikeResultSection(ByVal value As String) As Boolean
    Dim token As String

    token = RH_NormalizeToken(value)
    RH_LooksLikeResultSection = (token = "TOTAL" Or token = "PERCENTAGE" Or _
                                 InStr(token, "RESULT") > 0 Or InStr(token, "TOPPER") > 0 Or _
                                 InStr(token, "CLASS") > 0 Or InStr(token, "SUBJECTWISE") > 0)
End Function

Private Function RH_LooksLikeSummaryRow(ByVal value As String) As Boolean
    Dim token As String

    token = RH_NormalizeToken(value)
    RH_LooksLikeSummaryRow = (InStr(token, "SUBJECT") > 0 Or InStr(token, "TOPPER") > 0 Or _
                              InStr(token, "CLASSRESULT") > 0 Or InStr(token, "ANALYSIS") > 0 Or _
                              InStr(token, "TOTAL") > 0)
End Function

Private Function RH_ExtractClassName(ByVal sheetName As String, ByVal fallback As String) As String
    If InStr(1, sheetName, "-", vbTextCompare) > 0 Then
        RH_ExtractClassName = sheetName
    ElseIf Len(fallback) > 0 Then
        RH_ExtractClassName = fallback
    Else
        RH_ExtractClassName = sheetName
    End If
End Function

Private Function RH_ExtractSemester(ByVal ws As Worksheet, ByVal fallback As String) As String
    Dim found As Range
    Dim value As String
    Dim rightValue As String
    Dim parsedValue As String

    Set found = RH_FindCellContaining(ws, "Sem")
    If Not found Is Nothing Then
        value = RH_CleanText(found.Value)
        rightValue = RH_CleanText(found.Offset(0, 1).Value)

        parsedValue = RH_ParseSemesterValue(value)
        If Len(parsedValue) = 0 Then parsedValue = RH_ParseSemesterValue(rightValue)
        RH_ExtractSemester = parsedValue
    End If

    If Len(RH_ExtractSemester) = 0 Then RH_ExtractSemester = fallback
End Function

Private Function RH_ParseSemesterValue(ByVal value As String) As String
    Dim token As String

    token = UCase$(RH_CleanText(value))
    token = Replace(token, "SEMESTER", "")
    token = Replace(token, "SEM", "")
    token = Replace(token, ":", "")
    token = Replace(token, "-", "")
    token = Replace(token, " ", "")

    Select Case token
        Case "1", "I": RH_ParseSemesterValue = "1"
        Case "2", "II": RH_ParseSemesterValue = "2"
        Case "3", "III": RH_ParseSemesterValue = "3"
        Case "4", "IV": RH_ParseSemesterValue = "4"
        Case "5", "V": RH_ParseSemesterValue = "5"
        Case "6", "VI": RH_ParseSemesterValue = "6"
        Case "ODD": RH_ParseSemesterValue = "Odd"
        Case "EVEN": RH_ParseSemesterValue = "Even"
        Case Else
            If Len(token) > 0 And IsNumeric(token) Then RH_ParseSemesterValue = token
    End Select
End Function

Private Function RH_StatusText(ByVal value As Variant) As String
    If IsNumeric(value) Then
        RH_StatusText = vbNullString
    Else
        RH_StatusText = RH_CleanText(value)
    End If
End Function

Private Function RH_ObtainedMarks(ByVal value As Variant) As Variant
    If IsNumeric(value) Then
        RH_ObtainedMarks = CDbl(value)
    Else
        RH_ObtainedMarks = Empty
    End If
End Function

Private Function RH_IsCondolence(ByVal value As Variant) As Boolean
    Dim token As String

    token = RH_NormalizeToken(value)
    RH_IsCondolence = (InStr(token, "COND") > 0 Or InStr(token, "CONDO") > 0)
End Function

Private Function RH_IsATKT(ByVal value As Variant) As Boolean
    RH_IsATKT = (InStr(RH_NormalizeToken(value), "ATKT") > 0)
End Function

Private Function RH_IsFail(ByVal value As Variant, ByVal maxMarks As Double, ByVal passPercent As Double) As Boolean
    Dim token As String
    Dim passMarks As Double

    token = RH_NormalizeToken(value)
    If Len(token) = 0 Then Exit Function

    If token = "F" Or token = "FAIL" Or token = "AB" Or token = "ABS" Or token = "ABSENT" Or _
       InStr(token, "FAIL") > 0 Or InStr(token, "ABSENT") > 0 Then
        RH_IsFail = True
        Exit Function
    End If

    If RH_IsATKT(value) Then
        RH_IsFail = True
        Exit Function
    End If

    If IsNumeric(value) And maxMarks > 0 Then
        passMarks = maxMarks * passPercent / 100#
        RH_IsFail = (CDbl(value) < passMarks)
    End If
End Function
