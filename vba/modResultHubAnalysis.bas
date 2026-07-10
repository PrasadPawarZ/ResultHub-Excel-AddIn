Attribute VB_Name = "modResultHubAnalysis"
Option Explicit

Public Sub RH_GenerateAnalysis(Optional ByVal wb As Workbook)
    Dim marks As ListObject
    Dim studentResults As ListObject
    Dim subjectResults As ListObject
    Dim data As Variant
    Dim students As Object
    Dim subjectStudents As Object
    Dim i As Long
    Dim key As String
    Dim subjectKey As String
    Dim bucket As Object
    Dim subjectBucket As Object
    Dim idxStudentKey As Long
    Dim idxAcademicYear As Long
    Dim idxDepartment As Long
    Dim idxClassName As Long
    Dim idxSemester As Long
    Dim idxRollNo As Long
    Dim idxEnrollmentNo As Long
    Dim idxStudentName As Long
    Dim idxSubjectCode As Long
    Dim idxSubjectName As Long
    Dim idxTeacherName As Long
    Dim idxMaxMarks As Long
    Dim idxObtainedMarks As Long
    Dim idxIsFail As Long
    Dim idxIsATKT As Long
    Dim idxIsCondolence As Long
    Dim maxMarks As Double
    Dim obtainedMarks As Double

    If wb Is Nothing Then Set wb = ActiveWorkbook

    RH_SetBusy True
    On Error GoTo CleanFail

    RH_PrepareResultHubWorkbook wb, False
    Set marks = RH_GetTable(wb, RH_TABLE_MARKS)

    If marks Is Nothing Then
        RH_ShowMessage "No normalized marks found. Import or normalize result sheets first.", vbInformation
        GoTo CleanExit
    End If
    If marks.DataBodyRange Is Nothing Then
        RH_ShowMessage "No normalized marks found. Import or normalize result sheets first.", vbInformation
        GoTo CleanExit
    End If

    Set studentResults = RH_GetTable(wb, RH_TABLE_STUDENT_RESULTS)
    Set subjectResults = RH_GetTable(wb, RH_TABLE_SUBJECT_RESULTS)
    RH_ClearTable studentResults
    RH_ClearTable subjectResults

    data = marks.DataBodyRange.Value
    Set students = CreateObject("Scripting.Dictionary")
    Set subjectStudents = CreateObject("Scripting.Dictionary")

    idxStudentKey = RH_TableColumnIndex(marks, "StudentKey")
    idxAcademicYear = RH_TableColumnIndex(marks, "AcademicYear")
    idxDepartment = RH_TableColumnIndex(marks, "Department")
    idxClassName = RH_TableColumnIndex(marks, "ClassName")
    idxSemester = RH_TableColumnIndex(marks, "Semester")
    idxRollNo = RH_TableColumnIndex(marks, "RollNo")
    idxEnrollmentNo = RH_TableColumnIndex(marks, "EnrollmentNo")
    idxStudentName = RH_TableColumnIndex(marks, "StudentName")
    idxSubjectCode = RH_TableColumnIndex(marks, "SubjectCode")
    idxSubjectName = RH_TableColumnIndex(marks, "SubjectName")
    idxTeacherName = RH_TableColumnIndex(marks, "TeacherName")
    idxMaxMarks = RH_TableColumnIndex(marks, "MaxMarks")
    idxObtainedMarks = RH_TableColumnIndex(marks, "ObtainedMarks")
    idxIsFail = RH_TableColumnIndex(marks, "IsFail")
    idxIsATKT = RH_TableColumnIndex(marks, "IsATKT")
    idxIsCondolence = RH_TableColumnIndex(marks, "IsCondolence")

    For i = 1 To UBound(data, 1)
        key = RH_CleanText(data(i, idxStudentKey))
        If Len(key) > 0 Then
            If Not students.Exists(key) Then
                Set bucket = RH_NewStudentBucket(data, i, idxAcademicYear, idxDepartment, idxClassName, idxSemester, _
                                                 idxRollNo, idxEnrollmentNo, idxStudentName)
                students.Add key, bucket
            End If

            Set bucket = students(key)
            maxMarks = RH_ToDouble(data(i, idxMaxMarks), 0)
            obtainedMarks = RH_ToDouble(data(i, idxObtainedMarks), 0)

            If maxMarks > 0 Then
                bucket("MaxMarks") = CDbl(bucket("MaxMarks")) + maxMarks
                If IsNumeric(data(i, idxObtainedMarks)) Then bucket("TotalMarks") = CDbl(bucket("TotalMarks")) + obtainedMarks
            End If

            If RH_ToBoolean(data(i, idxIsFail)) Then bucket("FailedComponents") = CLng(bucket("FailedComponents")) + 1
            If RH_ToBoolean(data(i, idxIsATKT)) Then bucket("ATKTComponents") = CLng(bucket("ATKTComponents")) + 1
            If RH_ToBoolean(data(i, idxIsCondolence)) Then bucket("CondolenceComponents") = CLng(bucket("CondolenceComponents")) + 1

            subjectKey = key & "|" & RH_CleanText(data(i, idxSubjectCode))
            If Not subjectStudents.Exists(subjectKey) Then
                Set subjectBucket = RH_NewSubjectStudentBucket(data, i, idxAcademicYear, idxDepartment, idxClassName, _
                                                               idxSemester, idxStudentName, idxSubjectCode, idxSubjectName, _
                                                               idxTeacherName)
                subjectStudents.Add subjectKey, subjectBucket
            End If

            Set subjectBucket = subjectStudents(subjectKey)
            If maxMarks > 0 Then
                subjectBucket("MaxMarks") = CDbl(subjectBucket("MaxMarks")) + maxMarks
                If IsNumeric(data(i, idxObtainedMarks)) Then subjectBucket("TotalMarks") = CDbl(subjectBucket("TotalMarks")) + obtainedMarks
            End If
            If RH_ToBoolean(data(i, idxIsFail)) Then subjectBucket("FailedComponents") = CLng(subjectBucket("FailedComponents")) + 1
            If RH_ToBoolean(data(i, idxIsATKT)) Then subjectBucket("ATKTComponents") = CLng(subjectBucket("ATKTComponents")) + 1
        End If
    Next i

    RH_WriteStudentResults wb, students, studentResults
    RH_WriteSubjectResults wb, subjectStudents, subjectResults
    RH_BuildAnalysisSheet wb, students
    RH_LogMessage wb, "Info", "Analysis", "Generated student, subject, and class analysis.", wb.Name
    RH_ShowMessage "Analysis generated successfully.", vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    RH_SetBusy False
    RH_ShowMessage "Analysis failed: " & Err.Description, vbExclamation
End Sub

Private Function RH_NewStudentBucket(ByVal data As Variant, ByVal rowIndex As Long, ByVal idxAcademicYear As Long, _
                                     ByVal idxDepartment As Long, ByVal idxClassName As Long, ByVal idxSemester As Long, _
                                     ByVal idxRollNo As Long, ByVal idxEnrollmentNo As Long, ByVal idxStudentName As Long) As Object
    Set RH_NewStudentBucket = CreateObject("Scripting.Dictionary")
    RH_NewStudentBucket.Add "AcademicYear", RH_CleanText(data(rowIndex, idxAcademicYear))
    RH_NewStudentBucket.Add "Department", RH_CleanText(data(rowIndex, idxDepartment))
    RH_NewStudentBucket.Add "ClassName", RH_CleanText(data(rowIndex, idxClassName))
    RH_NewStudentBucket.Add "Semester", RH_CleanText(data(rowIndex, idxSemester))
    RH_NewStudentBucket.Add "RollNo", RH_CleanText(data(rowIndex, idxRollNo))
    RH_NewStudentBucket.Add "EnrollmentNo", RH_CleanText(data(rowIndex, idxEnrollmentNo))
    RH_NewStudentBucket.Add "StudentName", RH_CleanText(data(rowIndex, idxStudentName))
    RH_NewStudentBucket.Add "SeatNo", vbNullString
    RH_NewStudentBucket.Add "TotalMarks", 0#
    RH_NewStudentBucket.Add "MaxMarks", 0#
    RH_NewStudentBucket.Add "FailedComponents", 0&
    RH_NewStudentBucket.Add "ATKTComponents", 0&
    RH_NewStudentBucket.Add "CondolenceComponents", 0&
End Function

Private Function RH_NewSubjectStudentBucket(ByVal data As Variant, ByVal rowIndex As Long, ByVal idxAcademicYear As Long, _
                                            ByVal idxDepartment As Long, ByVal idxClassName As Long, ByVal idxSemester As Long, _
                                            ByVal idxStudentName As Long, ByVal idxSubjectCode As Long, _
                                            ByVal idxSubjectName As Long, ByVal idxTeacherName As Long) As Object
    Set RH_NewSubjectStudentBucket = CreateObject("Scripting.Dictionary")
    RH_NewSubjectStudentBucket.Add "AcademicYear", RH_CleanText(data(rowIndex, idxAcademicYear))
    RH_NewSubjectStudentBucket.Add "Department", RH_CleanText(data(rowIndex, idxDepartment))
    RH_NewSubjectStudentBucket.Add "ClassName", RH_CleanText(data(rowIndex, idxClassName))
    RH_NewSubjectStudentBucket.Add "Semester", RH_CleanText(data(rowIndex, idxSemester))
    RH_NewSubjectStudentBucket.Add "StudentName", RH_CleanText(data(rowIndex, idxStudentName))
    RH_NewSubjectStudentBucket.Add "SubjectCode", RH_CleanText(data(rowIndex, idxSubjectCode))
    RH_NewSubjectStudentBucket.Add "SubjectName", RH_CleanText(data(rowIndex, idxSubjectName))
    RH_NewSubjectStudentBucket.Add "TeacherName", RH_CleanText(data(rowIndex, idxTeacherName))
    RH_NewSubjectStudentBucket.Add "TotalMarks", 0#
    RH_NewSubjectStudentBucket.Add "MaxMarks", 0#
    RH_NewSubjectStudentBucket.Add "FailedComponents", 0&
    RH_NewSubjectStudentBucket.Add "ATKTComponents", 0&
End Function

Private Sub RH_WriteStudentResults(ByVal wb As Workbook, ByVal students As Object, ByVal outputTable As ListObject)
    Dim key As Variant
    Dim bucket As Object
    Dim percentage As Double
    Dim resultStatus As String
    Dim resultCategory As String
    Dim atktLimit As Long

    atktLimit = CLng(RH_ConfigNumber(wb, "ATKTMaxFailedComponents", 2))

    For Each key In students.Keys
        Set bucket = students(key)
        percentage = RH_SafePercent(CDbl(bucket("TotalMarks")), CDbl(bucket("MaxMarks"))) * 100#
        resultStatus = RH_ResultStatus(bucket, percentage, atktLimit)
        resultCategory = RH_ResultCategory(wb, percentage, resultStatus)

        RH_AppendRow outputTable, Array(key, bucket("AcademicYear"), bucket("Department"), bucket("ClassName"), _
                                        bucket("Semester"), bucket("RollNo"), bucket("EnrollmentNo"), _
                                        bucket("StudentName"), bucket("SeatNo"), CDbl(bucket("TotalMarks")), _
                                        CDbl(bucket("MaxMarks")), percentage, CLng(bucket("FailedComponents")), _
                                        CLng(bucket("ATKTComponents")), CLng(bucket("CondolenceComponents")), _
                                        resultCategory, resultStatus)
    Next key
End Sub

Private Sub RH_WriteSubjectResults(ByVal wb As Workbook, ByVal subjectStudents As Object, ByVal outputTable As ListObject)
    Dim summaries As Object
    Dim key As Variant
    Dim summaryKey As String
    Dim bucket As Object
    Dim summary As Object
    Dim percentage As Double
    Dim atktLimit As Long

    Set summaries = CreateObject("Scripting.Dictionary")
    atktLimit = CLng(RH_ConfigNumber(wb, "ATKTMaxFailedComponents", 2))

    For Each key In subjectStudents.Keys
        Set bucket = subjectStudents(key)
        summaryKey = bucket("AcademicYear") & "|" & bucket("Department") & "|" & bucket("ClassName") & "|" & _
                     bucket("Semester") & "|" & bucket("SubjectCode")

        If Not summaries.Exists(summaryKey) Then
            Set summary = CreateObject("Scripting.Dictionary")
            summary.Add "AcademicYear", bucket("AcademicYear")
            summary.Add "Department", bucket("Department")
            summary.Add "ClassName", bucket("ClassName")
            summary.Add "Semester", bucket("Semester")
            summary.Add "SubjectCode", bucket("SubjectCode")
            summary.Add "SubjectName", bucket("SubjectName")
            summary.Add "TeacherName", bucket("TeacherName")
            summary.Add "Appeared", 0&
            summary.Add "Pass", 0&
            summary.Add "Fail", 0&
            summary.Add "ATKT", 0&
            summary.Add "HighestPercentage", 0#
            summary.Add "Topper", vbNullString
            summaries.Add summaryKey, summary
        End If

        Set summary = summaries(summaryKey)
        percentage = RH_SafePercent(CDbl(bucket("TotalMarks")), CDbl(bucket("MaxMarks"))) * 100#
        summary("Appeared") = CLng(summary("Appeared")) + 1

        If CLng(bucket("FailedComponents")) = 0 Then
            summary("Pass") = CLng(summary("Pass")) + 1
        ElseIf CLng(bucket("FailedComponents")) <= atktLimit Or CLng(bucket("ATKTComponents")) > 0 Then
            summary("ATKT") = CLng(summary("ATKT")) + 1
        Else
            summary("Fail") = CLng(summary("Fail")) + 1
        End If

        If percentage >= CDbl(summary("HighestPercentage")) Then
            summary("HighestPercentage") = percentage
            summary("Topper") = bucket("StudentName")
        End If
    Next key

    For Each key In summaries.Keys
        Set summary = summaries(key)
        RH_AppendRow outputTable, Array(summary("AcademicYear"), summary("Department"), summary("ClassName"), _
                                        summary("Semester"), summary("SubjectCode"), summary("SubjectName"), _
                                        summary("TeacherName"), CLng(summary("Appeared")), CLng(summary("Pass")), CLng(summary("Fail")), _
                                        CLng(summary("ATKT")), RH_SafePercent(CDbl(summary("Pass")), CDbl(summary("Appeared"))) * 100#, _
                                        CDbl(summary("HighestPercentage")), summary("Topper"))
    Next key
End Sub

Private Function RH_ResultStatus(ByVal bucket As Object, ByVal percentage As Double, ByVal atktLimit As Long) As String
    If CLng(bucket("CondolenceComponents")) > 0 Then
        RH_ResultStatus = "Condolence"
    ElseIf CLng(bucket("FailedComponents")) = 0 Then
        RH_ResultStatus = "Pass"
    ElseIf CLng(bucket("FailedComponents")) <= atktLimit Or CLng(bucket("ATKTComponents")) > 0 Then
        RH_ResultStatus = "ATKT"
    Else
        RH_ResultStatus = "Fail"
    End If
End Function

Private Function RH_ResultCategory(ByVal wb As Workbook, ByVal percentage As Double, ByVal status As String) As String
    If status <> "Pass" Then
        RH_ResultCategory = status
    ElseIf percentage >= RH_ConfigNumber(wb, "DistinctionPercent", 75) Then
        RH_ResultCategory = "Distinction"
    ElseIf percentage >= RH_ConfigNumber(wb, "FirstClassPercent", 60) Then
        RH_ResultCategory = "First Class"
    ElseIf percentage >= RH_ConfigNumber(wb, "SecondClassPercent", 45) Then
        RH_ResultCategory = "Second Class"
    ElseIf percentage >= RH_ConfigNumber(wb, "PassClassPercent", 40) Then
        RH_ResultCategory = "Pass Class"
    Else
        RH_ResultCategory = "Fail"
    End If
End Function

Private Sub RH_BuildAnalysisSheet(ByVal wb As Workbook, ByVal students As Object)
    Dim ws As Worksheet
    Dim summaries As Object
    Dim key As Variant
    Dim bucket As Object
    Dim summary As Object
    Dim summaryKey As String
    Dim percentage As Double
    Dim status As String
    Dim category As String
    Dim atktLimit As Long
    Dim rowNo As Long
    Dim classTable As ListObject
    Dim subjectTable As ListObject

    Set ws = RH_GetOrCreateSheet(wb, RH_ANALYSIS_SHEET)
    RH_ResetReportSheet ws
    Set summaries = CreateObject("Scripting.Dictionary")
    atktLimit = CLng(RH_ConfigNumber(wb, "ATKTMaxFailedComponents", 2))

    For Each key In students.Keys
        Set bucket = students(key)
        percentage = RH_SafePercent(CDbl(bucket("TotalMarks")), CDbl(bucket("MaxMarks"))) * 100#
        status = RH_ResultStatus(bucket, percentage, atktLimit)
        category = RH_ResultCategory(wb, percentage, status)
        summaryKey = bucket("AcademicYear") & "|" & bucket("Department") & "|" & bucket("ClassName") & "|" & bucket("Semester")

        If Not summaries.Exists(summaryKey) Then
            Set summary = RH_NewClassSummary(bucket)
            summaries.Add summaryKey, summary
        End If

        Set summary = summaries(summaryKey)
        summary("Appeared") = CLng(summary("Appeared")) + 1

        Select Case category
            Case "Distinction": summary("Distinction") = CLng(summary("Distinction")) + 1
            Case "First Class": summary("FirstClass") = CLng(summary("FirstClass")) + 1
            Case "Second Class": summary("SecondClass") = CLng(summary("SecondClass")) + 1
            Case "Pass Class": summary("PassClass") = CLng(summary("PassClass")) + 1
        End Select

        Select Case status
            Case "Pass": summary("ClearPass") = CLng(summary("ClearPass")) + 1
            Case "ATKT": summary("ATKT") = CLng(summary("ATKT")) + 1
            Case "Fail": summary("Fail") = CLng(summary("Fail")) + 1
            Case "Condolence": summary("Condolence") = CLng(summary("Condolence")) + 1
        End Select

        RH_UpdateTopThree summary, RH_CleanText(bucket("StudentName")), percentage
    Next key

    ws.Range("A1").Value = "Result Hub Analysis"
    ws.Range("A2").Value = "Generated At"
    ws.Range("B2").Value = Now
    ws.Range("A3").Value = "Department"
    ws.Range("B3").Value = RH_ConfigValue(wb, "Department", gRHDepartment)
    ws.Range("A1:B3").Font.Bold = True

    rowNo = 5
    Set classTable = RH_CreateReportTable(ws, RH_TABLE_CLASS_SUMMARY, "A" & rowNo, _
        Array("Academic Year", "Department", "Class", "Semester", "Appeared Student", "Distinction", _
              "First Class", "Second Class", "Pass Class", "Fail", "ATKT", "Condolence", _
              "% Result Clear Pass", "% Result With ATKT", "Topper 1", "Topper 1 %", _
              "Topper 2", "Topper 2 %", "Topper 3", "Topper 3 %"))

    For Each key In summaries.Keys
        Set summary = summaries(key)
        RH_AppendRow classTable, Array(summary("AcademicYear"), summary("Department"), summary("ClassName"), _
                                       summary("Semester"), CLng(summary("Appeared")), CLng(summary("Distinction")), _
                                       CLng(summary("FirstClass")), CLng(summary("SecondClass")), _
                                       CLng(summary("PassClass")), CLng(summary("Fail")), CLng(summary("ATKT")), _
                                       CLng(summary("Condolence")), _
                                       RH_SafePercent(CDbl(summary("ClearPass")), CDbl(summary("Appeared"))) * 100#, _
                                       RH_SafePercent(CDbl(summary("ClearPass")) + CDbl(summary("ATKT")), CDbl(summary("Appeared"))) * 100#, _
                                       summary("Top1Name"), summary("Top1Pct"), summary("Top2Name"), summary("Top2Pct"), _
                                       summary("Top3Name"), summary("Top3Pct"))
    Next key

    rowNo = classTable.Range.Row + classTable.Range.Rows.Count + 3
    ws.Cells(rowNo, 1).Value = "Subject Result Summary"
    ws.Cells(rowNo, 1).Font.Bold = True
    Set subjectTable = RH_CopyTableToReport(wb, RH_TABLE_SUBJECT_RESULTS, ws, "A" & CStr(rowNo + 1), "tblRHSubjectSummaryReport")

    RH_AutoFitUsedRange ws
    If Not subjectTable Is Nothing Then subjectTable.Range.Columns.AutoFit
    classTable.Range.Columns.AutoFit
End Sub

Private Function RH_NewClassSummary(ByVal bucket As Object) As Object
    Set RH_NewClassSummary = CreateObject("Scripting.Dictionary")
    RH_NewClassSummary.Add "AcademicYear", bucket("AcademicYear")
    RH_NewClassSummary.Add "Department", bucket("Department")
    RH_NewClassSummary.Add "ClassName", bucket("ClassName")
    RH_NewClassSummary.Add "Semester", bucket("Semester")
    RH_NewClassSummary.Add "Appeared", 0&
    RH_NewClassSummary.Add "Distinction", 0&
    RH_NewClassSummary.Add "FirstClass", 0&
    RH_NewClassSummary.Add "SecondClass", 0&
    RH_NewClassSummary.Add "PassClass", 0&
    RH_NewClassSummary.Add "Fail", 0&
    RH_NewClassSummary.Add "ATKT", 0&
    RH_NewClassSummary.Add "Condolence", 0&
    RH_NewClassSummary.Add "ClearPass", 0&
    RH_NewClassSummary.Add "Top1Name", vbNullString
    RH_NewClassSummary.Add "Top1Pct", 0#
    RH_NewClassSummary.Add "Top2Name", vbNullString
    RH_NewClassSummary.Add "Top2Pct", 0#
    RH_NewClassSummary.Add "Top3Name", vbNullString
    RH_NewClassSummary.Add "Top3Pct", 0#
End Function

Private Sub RH_UpdateTopThree(ByVal summary As Object, ByVal studentName As String, ByVal percentage As Double)
    If percentage >= CDbl(summary("Top1Pct")) Then
        summary("Top3Name") = summary("Top2Name")
        summary("Top3Pct") = summary("Top2Pct")
        summary("Top2Name") = summary("Top1Name")
        summary("Top2Pct") = summary("Top1Pct")
        summary("Top1Name") = studentName
        summary("Top1Pct") = percentage
    ElseIf percentage >= CDbl(summary("Top2Pct")) Then
        summary("Top3Name") = summary("Top2Name")
        summary("Top3Pct") = summary("Top2Pct")
        summary("Top2Name") = studentName
        summary("Top2Pct") = percentage
    ElseIf percentage >= CDbl(summary("Top3Pct")) Then
        summary("Top3Name") = studentName
        summary("Top3Pct") = percentage
    End If
End Sub

Private Sub RH_ResetReportSheet(ByVal ws As Worksheet)
    Dim i As Long

    For i = ws.ListObjects.Count To 1 Step -1
        ws.ListObjects(i).Delete
    Next i
    ws.Cells.Clear
End Sub

Private Function RH_CreateReportTable(ByVal ws As Worksheet, ByVal tableName As String, ByVal startCell As String, ByVal headers As Variant) As ListObject
    Set RH_CreateReportTable = RH_EnsureTable(ws, tableName, headers, startCell)
    RH_CreateReportTable.TableStyle = "TableStyleMedium4"
End Function

Private Function RH_CopyTableToReport(ByVal wb As Workbook, ByVal sourceTableName As String, ByVal ws As Worksheet, _
                                      ByVal startCell As String, ByVal outputTableName As String) As ListObject
    Dim sourceTable As ListObject
    Dim targetRange As Range

    Set sourceTable = RH_GetTable(wb, sourceTableName)
    If sourceTable Is Nothing Then Exit Function
    If sourceTable.DataBodyRange Is Nothing Then Exit Function

    Set targetRange = ws.Range(startCell).Resize(sourceTable.Range.Rows.Count, sourceTable.Range.Columns.Count)
    targetRange.Value = sourceTable.Range.Value
    Set RH_CopyTableToReport = ws.ListObjects.Add(xlSrcRange, targetRange, , xlYes)
    RH_CopyTableToReport.Name = outputTableName
    RH_CopyTableToReport.TableStyle = "TableStyleMedium9"
End Function
