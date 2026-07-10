Attribute VB_Name = "modResultHubAI"
Option Explicit

Public Sub RH_GenerateAIInsights(Optional ByVal wb As Workbook)
    Dim marks As ListObject
    Dim studentResults As ListObject
    Dim subjectResults As ListObject
    Dim ws As Worksheet
    Dim studentGapMap As Object
    Dim peerPassMap As Object
    Dim studentRiskRows As Collection
    Dim learningGapRows As Collection
    Dim biasRows As Collection
    Dim lessonRows As Collection
    Dim teacherActionRows As Collection
    Dim startRow As Long
    Dim oldSilentMode As Boolean

    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)

    RH_DebugCheckpoint "AI: start"
    RH_SetBusy True
    On Error GoTo CleanFail

    RH_PrepareResultHubWorkbook wb, False
    RH_DebugCheckpoint "AI: prepared"
    Set marks = RH_GetTable(wb, RH_TABLE_MARKS)
    Set studentResults = RH_GetTable(wb, RH_TABLE_STUDENT_RESULTS)
    Set subjectResults = RH_GetTable(wb, RH_TABLE_SUBJECT_RESULTS)
    RH_DebugCheckpoint "AI: source tables read"

    If RH_TableHasNoRows(studentResults) Then
        If Not RH_TableHasNoRows(marks) Then
            oldSilentMode = gRHSilentMode
            gRHSilentMode = True
            RH_GenerateAnalysis wb
            gRHSilentMode = oldSilentMode
            Set studentResults = RH_GetTable(wb, RH_TABLE_STUDENT_RESULTS)
            Set subjectResults = RH_GetTable(wb, RH_TABLE_SUBJECT_RESULTS)
        End If
    End If

    Set ws = RH_GetOrCreateSheet(wb, RH_AI_SHEET)
    RH_DeleteAITables ws
    ws.Cells.Clear
    RH_DrawAIInsightsHeader ws
    RH_DebugCheckpoint "AI: sheet reset"

    Set studentGapMap = RH_BuildStudentGapMap(marks)
    RH_DebugCheckpoint "AI: student gap map built"
    Set peerPassMap = RH_BuildPeerPassMap(subjectResults)
    RH_DebugCheckpoint "AI: peer pass map built"
    Set studentRiskRows = RH_CollectStudentRiskRows(studentResults, studentGapMap)
    RH_DebugCheckpoint "AI: student risk rows=" & studentRiskRows.Count
    Set learningGapRows = RH_CollectLearningGapRows(subjectResults)
    RH_DebugCheckpoint "AI: learning gap rows=" & learningGapRows.Count
    Set biasRows = RH_CollectBiasAuditRows(subjectResults, peerPassMap)
    RH_DebugCheckpoint "AI: bias rows=" & biasRows.Count
    Set lessonRows = RH_CollectLessonPlanRows(subjectResults)
    RH_DebugCheckpoint "AI: lesson rows=" & lessonRows.Count
    Set teacherActionRows = RH_CollectTeacherActionRows(studentRiskRows)
    RH_DebugCheckpoint "AI: teacher action rows=" & teacherActionRows.Count

    startRow = 6
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_STUDENT_RISK, "Adaptive Feedback: At-Risk Students", startRow, studentRiskRows, "TableStyleMedium4")
    RH_DebugCheckpoint "AI: student risk table written"
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_LEARNING_GAPS, "Learning Gap Detection by Subject", startRow, learningGapRows, "TableStyleMedium2")
    RH_DebugCheckpoint "AI: learning gap table written"
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_BIAS_AUDIT, "Explainable Bias and Fairness Audit", startRow, biasRows, "TableStyleMedium7")
    RH_DebugCheckpoint "AI: bias table written"
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_LESSON_PLANS, "Generative AI Lesson Plan Co-Creation Prompts", startRow, lessonRows, "TableStyleMedium5")
    RH_DebugCheckpoint "AI: lesson table written"
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_TEACHER_ACTIONS, "Teacher Intervention Action List", startRow, teacherActionRows, "TableStyleMedium6")
    RH_DebugCheckpoint "AI: teacher action table written"

    RH_FormatAIInsightsSheet ws
    RH_DebugCheckpoint "AI: sheet formatted"
    RH_CreateAIModelPlan wb
    RH_DebugCheckpoint "AI: model plan created"
    ws.Activate
    RH_DebugCheckpoint "AI: done"

    If studentRiskRows.Count = 0 And learningGapRows.Count = 0 Then
        RH_ShowMessage "AI Insights sheet created. Import data and generate analysis to populate risk, gap, and bias tables.", vbInformation
    Else
        RH_ShowMessage "AI Insights generated. Review risk bands, learning gaps, bias flags, and teacher actions.", vbInformation
    End If

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    gRHSilentMode = oldSilentMode
    RH_SetBusy False
    RH_ShowMessage "AI Insights failed: " & Err.Description, vbExclamation
End Sub

Public Sub RH_CreateAIModelPlan(Optional ByVal wb As Workbook)
    Dim ws As Worksheet
    Dim roadmapRows As Collection
    Dim benchmarkRows As Collection
    Dim startRow As Long

    RH_DebugCheckpoint "AIModelPlan: start"
    If wb Is Nothing Then Set wb = RH_TargetWorkbook(True)
    Set ws = RH_GetOrCreateSheet(wb, RH_AI_MODEL_PLAN_SHEET)
    RH_DeleteAITables ws
    ws.Cells.Clear
    RH_DrawAIModelHeader ws
    RH_DebugCheckpoint "AIModelPlan: sheet reset"

    Set roadmapRows = New Collection
    roadmapRows.Add Array("AI-Driven Adaptive Feedback", "Student risk score, primary gap, and intervention table", "Logistic regression / rules", "XGBoost + transformer embeddings", "Marks, attendance, quiz history, LMS activity", "Accuracy, recall for at-risk students, teacher usefulness", "SHAP explanation; avoid using protected attributes directly", "Implemented locally as explainable rule-based prototype")
    roadmapRows.Add Array("Bias Detection in Automated Grading", "Pass-rate deviation and teacher/subject fairness audit", "TF-IDF + SVM for text rubrics or simple score statistics", "BERT/RoBERTa with SHAP/LIME", "Answer text, rubric scores, teacher identifiers, moderation labels", "AUC, equalized odds, false positive gap", "Fairness audit before acting on any teacher/student flag", "Implemented for numeric results; text grading is roadmap")
    roadmapRows.Add Array("Generative AI Lesson Plan Co-Creation", "Lesson plan prompts from weak subject/gap evidence", "Reusable teacher templates", "GPT / T5 / Claude style LLM comparison", "Curriculum, unit outcomes, gap tags, class level", "Teacher rating, A/B quiz improvement, alignment score", "Teacher approves output before classroom use", "Prompt and A/B metric generated")
    roadmapRows.Add Array("Classroom Engagement Analytics", "Can receive engagement score as future import column", "Attendance and participation counts", "CNN + speech/text transformers", "Video, audio, chat, attendance consent logs", "Engagement F1, privacy compliance, latency", "Consent, anonymization, no facial ID without approval", "Roadmap only")
    roadmapRows.Add Array("Ethical AI Tutors for Teacher Training", "Teacher intervention playbook and inclusive strategy prompts", "Rule-based scenarios", "Reinforcement learning scenario tutor", "Teacher responses, classroom scenarios, rubric feedback", "Scenario success rate, fairness rubric score", "Synthetic personas must not stereotype groups", "Local teacher action list implemented")
    roadmapRows.Add Array("AI-Enhanced Plagiarism Detection", "Roadmap: import assignment similarity and paraphrase risk", "String similarity / TF-IDF cosine", "RoBERTa / DeBERTa semantic similarity", "Assignments, references, citation labels", "Precision, recall, false-positive rate", "Human review required before misconduct action", "Roadmap only")
    roadmapRows.Add Array("Predictive Analytics for Student Retention", "Retention signal in student risk table", "Decision tree / logistic regression", "LightGBM / graph neural network", "Marks, attendance, fees status, mentoring notes, peer graph", "Recall at top risk decile, intervention success", "Use for support, not punishment", "Implemented locally as explainable risk signal")
    roadmapRows.Add Array("Special Education Resource Allocation", "Roadmap: resource need flags from support-plan data", "K-means clustering", "Fairness-aware / federated learning", "Support needs, assistive tech access, outcomes", "Resource equity, outcome uplift, privacy score", "Privacy-preserving and disability-sensitive review", "Roadmap only")

    Set benchmarkRows = New Collection
    benchmarkRows.Add Array("At-risk student prediction", "Rules / logistic regression", "XGBoost + transformer features", "Recall, precision, F1, calibration", "Group recall parity, SHAP feature audit", "Run advanced models outside VBA using Python, then import predictions")
    benchmarkRows.Add Array("Grading bias detection", "Score distribution statistics", "BERT/RoBERTa + SHAP/LIME", "AUC, false positive rate", "Equal opportunity difference", "Never treat bias flags as proof; require moderation")
    benchmarkRows.Add Array("Lesson plan generation", "Static templates", "GPT/T5/Claude comparison", "Teacher rating, curriculum alignment, A/B gain", "Accessibility and language-level review", "Keep generated plan editable in Excel")
    benchmarkRows.Add Array("Retention prediction", "Logistic regression / LightGBM", "GNN over student relationship graph", "Recall for dropout risk, lift chart", "False-positive parity across groups", "Use only with institution-approved data")
    benchmarkRows.Add Array("Resource allocation", "Cluster statistics", "Federated fairness-aware model", "Outcome uplift, allocation efficiency", "Disparate impact and privacy audit", "Use aggregated reports where possible")

    startRow = 5
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_MODEL_ROADMAP, "AI Enhancement Roadmap", startRow, roadmapRows, "TableStyleMedium4")
    RH_DebugCheckpoint "AIModelPlan: roadmap written"
    startRow = RH_WriteAISection(ws, RH_TABLE_AI_MODEL_BENCHMARKS, "Model Comparison and Ethical Validation Plan", startRow, benchmarkRows, "TableStyleMedium2")
    RH_DebugCheckpoint "AIModelPlan: benchmarks written"
    RH_FormatAIModelSheet ws
    RH_DebugCheckpoint "AIModelPlan: done"
End Sub

Private Function RH_CollectStudentRiskRows(ByVal studentResults As ListObject, ByVal studentGapMap As Object) As Collection
    Dim rows As Collection
    Dim data As Variant
    Dim i As Long
    Dim idxStudentKey As Long
    Dim idxAcademicYear As Long
    Dim idxDepartment As Long
    Dim idxClassName As Long
    Dim idxSemester As Long
    Dim idxRollNo As Long
    Dim idxEnrollmentNo As Long
    Dim idxStudentName As Long
    Dim idxPercentage As Long
    Dim idxFailed As Long
    Dim idxATKT As Long
    Dim idxCondolence As Long
    Dim idxStatus As Long
    Dim studentKey As String
    Dim percentage As Double
    Dim failedCount As Long
    Dim atktCount As Long
    Dim condolenceCount As Long
    Dim resultStatus As String
    Dim riskScore As Double
    Dim riskBand As String
    Dim primaryGap As String
    Dim retentionSignal As String
    Dim intervention As String
    Dim explanation As String

    Set rows = New Collection
    If RH_TableHasNoRows(studentResults) Then
        Set RH_CollectStudentRiskRows = rows
        Exit Function
    End If

    data = studentResults.DataBodyRange.Value
    idxStudentKey = RH_TableColumnIndex(studentResults, "StudentKey")
    idxAcademicYear = RH_TableColumnIndex(studentResults, "AcademicYear")
    idxDepartment = RH_TableColumnIndex(studentResults, "Department")
    idxClassName = RH_TableColumnIndex(studentResults, "ClassName")
    idxSemester = RH_TableColumnIndex(studentResults, "Semester")
    idxRollNo = RH_TableColumnIndex(studentResults, "RollNo")
    idxEnrollmentNo = RH_TableColumnIndex(studentResults, "EnrollmentNo")
    idxStudentName = RH_TableColumnIndex(studentResults, "StudentName")
    idxPercentage = RH_TableColumnIndex(studentResults, "Percentage")
    idxFailed = RH_TableColumnIndex(studentResults, "FailedComponents")
    idxATKT = RH_TableColumnIndex(studentResults, "ATKTComponents")
    idxCondolence = RH_TableColumnIndex(studentResults, "CondolenceComponents")
    idxStatus = RH_TableColumnIndex(studentResults, "ResultStatus")

    For i = 1 To UBound(data, 1)
        studentKey = RH_CleanText(data(i, idxStudentKey))
        percentage = RH_ToDouble(data(i, idxPercentage), 0)
        failedCount = CLng(RH_ToDouble(data(i, idxFailed), 0))
        atktCount = CLng(RH_ToDouble(data(i, idxATKT), 0))
        condolenceCount = CLng(RH_ToDouble(data(i, idxCondolence), 0))
        resultStatus = RH_CleanText(data(i, idxStatus))
        riskScore = RH_StudentRiskScore(percentage, failedCount, atktCount, condolenceCount, resultStatus)
        riskBand = RH_RiskBand(riskScore)
        primaryGap = RH_PrimaryGapText(studentGapMap, studentKey)
        retentionSignal = RH_RetentionSignal(riskScore, failedCount, atktCount, resultStatus)
        intervention = RH_StudentIntervention(riskBand, primaryGap)
        explanation = "Score uses percentage=" & Format$(percentage, "0.0") & _
                      ", failed components=" & failedCount & _
                      ", ATKT components=" & atktCount & _
                      ", condolence=" & condolenceCount & _
                      ", status=" & resultStatus & "."

        rows.Add Array(data(i, idxAcademicYear), data(i, idxDepartment), data(i, idxClassName), data(i, idxSemester), _
                       studentKey, data(i, idxRollNo), data(i, idxEnrollmentNo), data(i, idxStudentName), _
                       percentage, failedCount, atktCount, condolenceCount, riskScore, riskBand, _
                       retentionSignal, primaryGap, intervention, explanation)
    Next i

    Set RH_CollectStudentRiskRows = rows
End Function

Private Function RH_CollectLearningGapRows(ByVal subjectResults As ListObject) As Collection
    Dim rows As Collection
    Dim data As Variant
    Dim i As Long
    Dim appeared As Long
    Dim passPct As Double
    Dim failCount As Long
    Dim atktCount As Long
    Dim failRate As Double
    Dim atktRate As Double
    Dim severityScore As Double
    Dim gapBand As String
    Dim learningGap As String

    Set rows = New Collection
    If RH_TableHasNoRows(subjectResults) Then
        Set RH_CollectLearningGapRows = rows
        Exit Function
    End If

    data = subjectResults.DataBodyRange.Value
    For i = 1 To UBound(data, 1)
        appeared = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "Appeared")), 0))
        passPct = RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "PassPercentage")), 0)
        failCount = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "Fail")), 0))
        atktCount = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "ATKT")), 0))
        failRate = RH_SafePercent(failCount, appeared) * 100#
        atktRate = RH_SafePercent(atktCount, appeared) * 100#
        severityScore = Round((100# - passPct) * 0.65 + failRate * 0.25 + atktRate * 0.1, 1)
        gapBand = RH_GapBand(severityScore)
        learningGap = RH_LearningGapLabel(passPct, failRate, atktRate)

        rows.Add Array(data(i, RH_TableColumnIndex(subjectResults, "AcademicYear")), _
                       data(i, RH_TableColumnIndex(subjectResults, "Department")), _
                       data(i, RH_TableColumnIndex(subjectResults, "ClassName")), _
                       data(i, RH_TableColumnIndex(subjectResults, "Semester")), _
                       data(i, RH_TableColumnIndex(subjectResults, "SubjectCode")), _
                       data(i, RH_TableColumnIndex(subjectResults, "SubjectName")), _
                       data(i, RH_TableColumnIndex(subjectResults, "TeacherName")), _
                       appeared, passPct, failRate, atktRate, severityScore, gapBand, learningGap, _
                       RH_PedagogicalAdjustment(gapBand, learningGap))
    Next i

    Set RH_CollectLearningGapRows = rows
End Function

Private Function RH_CollectBiasAuditRows(ByVal subjectResults As ListObject, ByVal peerPassMap As Object) As Collection
    Dim rows As Collection
    Dim data As Variant
    Dim i As Long
    Dim classKey As String
    Dim appeared As Long
    Dim passPct As Double
    Dim peerAverage As Double
    Dim deviation As Double
    Dim biasRisk As String

    Set rows = New Collection
    If RH_TableHasNoRows(subjectResults) Then
        Set RH_CollectBiasAuditRows = rows
        Exit Function
    End If

    data = subjectResults.DataBodyRange.Value
    For i = 1 To UBound(data, 1)
        appeared = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "Appeared")), 0))
        passPct = RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "PassPercentage")), 0)
        classKey = RH_ClassPeerKey(data(i, RH_TableColumnIndex(subjectResults, "AcademicYear")), _
                                   data(i, RH_TableColumnIndex(subjectResults, "Department")), _
                                   data(i, RH_TableColumnIndex(subjectResults, "ClassName")), _
                                   data(i, RH_TableColumnIndex(subjectResults, "Semester")))
        peerAverage = RH_PeerAverage(peerPassMap, classKey, passPct)
        deviation = Round(passPct - peerAverage, 1)
        biasRisk = RH_BiasRisk(appeared, deviation)

        rows.Add Array(data(i, RH_TableColumnIndex(subjectResults, "AcademicYear")), _
                       data(i, RH_TableColumnIndex(subjectResults, "Department")), _
                       data(i, RH_TableColumnIndex(subjectResults, "ClassName")), _
                       data(i, RH_TableColumnIndex(subjectResults, "Semester")), _
                       data(i, RH_TableColumnIndex(subjectResults, "SubjectCode")), _
                       data(i, RH_TableColumnIndex(subjectResults, "SubjectName")), _
                       data(i, RH_TableColumnIndex(subjectResults, "TeacherName")), _
                       appeared, passPct, peerAverage, deviation, biasRisk, _
                       RH_BiasExplanation(biasRisk, passPct, peerAverage, deviation), _
                       RH_BiasMitigation(biasRisk))
    Next i

    Set RH_CollectBiasAuditRows = rows
End Function

Private Function RH_CollectLessonPlanRows(ByVal subjectResults As ListObject) As Collection
    Dim rows As Collection
    Dim data As Variant
    Dim i As Long
    Dim subjectName As String
    Dim passPct As Double
    Dim failCount As Long
    Dim atktCount As Long
    Dim appeared As Long
    Dim failRate As Double
    Dim atktRate As Double
    Dim learningGap As String

    Set rows = New Collection
    If RH_TableHasNoRows(subjectResults) Then
        Set RH_CollectLessonPlanRows = rows
        Exit Function
    End If

    data = subjectResults.DataBodyRange.Value
    For i = 1 To UBound(data, 1)
        appeared = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "Appeared")), 0))
        passPct = RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "PassPercentage")), 0)
        failCount = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "Fail")), 0))
        atktCount = CLng(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "ATKT")), 0))
        failRate = RH_SafePercent(failCount, appeared) * 100#
        atktRate = RH_SafePercent(atktCount, appeared) * 100#

        If passPct < 75 Or failCount > 0 Or atktCount > 0 Then
            subjectName = RH_CleanText(data(i, RH_TableColumnIndex(subjectResults, "SubjectName")))
            learningGap = RH_LearningGapLabel(passPct, failRate, atktRate)
            rows.Add Array(data(i, RH_TableColumnIndex(subjectResults, "AcademicYear")), _
                           data(i, RH_TableColumnIndex(subjectResults, "Department")), _
                           data(i, RH_TableColumnIndex(subjectResults, "ClassName")), _
                           data(i, RH_TableColumnIndex(subjectResults, "Semester")), _
                           data(i, RH_TableColumnIndex(subjectResults, "SubjectCode")), _
                           subjectName, learningGap, RH_LessonPlanOutline(learningGap), _
                           RH_LessonPrompt(subjectName, learningGap), _
                           "Compare next diagnostic quiz pass percentage with current pass percentage " & Format$(passPct, "0.0") & "%.")
        End If
    Next i

    Set RH_CollectLessonPlanRows = rows
End Function

Private Function RH_CollectTeacherActionRows(ByVal studentRiskRows As Collection) As Collection
    Dim rows As Collection
    Dim i As Long
    Dim rowValues As Variant
    Dim riskBand As String
    Dim riskScore As Double
    Dim followUpDate As Date

    Set rows = New Collection
    For i = 1 To studentRiskRows.Count
        rowValues = studentRiskRows(i)
        riskBand = RH_CleanText(rowValues(13))
        riskScore = RH_ToDouble(rowValues(12), 0)
        If riskBand = "High" Or riskBand = "Medium" Then
            If riskBand = "High" Then
                followUpDate = Date + 7
            Else
                followUpDate = Date + 14
            End If
            rows.Add Array(rowValues(4), rowValues(7), rowValues(2), rowValues(3), riskBand, riskScore, _
                           rowValues(15), RH_TeacherAction(riskBand), RH_InclusiveStrategy(riskBand), _
                           followUpDate, rowValues(17))
        End If
    Next i

    Set RH_CollectTeacherActionRows = rows
End Function

Private Function RH_BuildStudentGapMap(ByVal marks As ListObject) As Object
    Dim subjectAggs As Object
    Dim bestGaps As Object
    Dim bestScores As Object
    Dim data As Variant
    Dim i As Long
    Dim subjectKey As String
    Dim key As Variant
    Dim studentKey As String
    Dim bucket As Object
    Dim maxMarks As Double
    Dim obtainedMarks As Double
    Dim failCount As Long
    Dim percentValue As Double
    Dim gapScore As Double
    Dim gapInfo As Variant

    Set subjectAggs = CreateObject("Scripting.Dictionary")
    Set bestGaps = CreateObject("Scripting.Dictionary")
    Set bestScores = CreateObject("Scripting.Dictionary")

    If RH_TableHasNoRows(marks) Then
        Set RH_BuildStudentGapMap = bestGaps
        Exit Function
    End If

    data = marks.DataBodyRange.Value
    For i = 1 To UBound(data, 1)
        studentKey = RH_CleanText(data(i, RH_TableColumnIndex(marks, "StudentKey")))
        If Len(studentKey) > 0 Then
            subjectKey = studentKey & "|" & RH_CleanText(data(i, RH_TableColumnIndex(marks, "SubjectCode")))
            If Not subjectAggs.Exists(subjectKey) Then
                Set bucket = CreateObject("Scripting.Dictionary")
                bucket.Add "StudentKey", studentKey
                bucket.Add "SubjectCode", RH_CleanText(data(i, RH_TableColumnIndex(marks, "SubjectCode")))
                bucket.Add "SubjectName", RH_CleanText(data(i, RH_TableColumnIndex(marks, "SubjectName")))
                bucket.Add "TeacherName", RH_CleanText(data(i, RH_TableColumnIndex(marks, "TeacherName")))
                bucket.Add "MaxMarks", 0#
                bucket.Add "ObtainedMarks", 0#
                bucket.Add "FailCount", 0&
                subjectAggs.Add subjectKey, bucket
            End If

            Set bucket = subjectAggs(subjectKey)
            maxMarks = RH_ToDouble(data(i, RH_TableColumnIndex(marks, "MaxMarks")), 0)
            obtainedMarks = RH_ToDouble(data(i, RH_TableColumnIndex(marks, "ObtainedMarks")), 0)
            If maxMarks > 0 Then
                bucket("MaxMarks") = CDbl(bucket("MaxMarks")) + maxMarks
                If IsNumeric(data(i, RH_TableColumnIndex(marks, "ObtainedMarks"))) Then
                    bucket("ObtainedMarks") = CDbl(bucket("ObtainedMarks")) + obtainedMarks
                End If
            End If
            If RH_ToBoolean(data(i, RH_TableColumnIndex(marks, "IsFail"))) Then
                bucket("FailCount") = CLng(bucket("FailCount")) + 1
            End If
        End If
    Next i

    For Each key In subjectAggs.Keys
        Set bucket = subjectAggs(key)
        studentKey = bucket("StudentKey")
        percentValue = RH_SafePercent(CDbl(bucket("ObtainedMarks")), CDbl(bucket("MaxMarks"))) * 100#
        failCount = CLng(bucket("FailCount"))
        gapScore = (100# - percentValue) + failCount * 20#
        If Not bestScores.Exists(studentKey) Then
            bestScores(studentKey) = gapScore
            gapInfo = Array(bucket("SubjectCode"), bucket("SubjectName"), bucket("TeacherName"), percentValue, failCount)
            bestGaps(studentKey) = gapInfo
        ElseIf gapScore > CDbl(bestScores(studentKey)) Then
            bestScores(studentKey) = gapScore
            gapInfo = Array(bucket("SubjectCode"), bucket("SubjectName"), bucket("TeacherName"), percentValue, failCount)
            bestGaps(studentKey) = gapInfo
        End If
    Next key

    Set RH_BuildStudentGapMap = bestGaps
End Function

Private Function RH_BuildPeerPassMap(ByVal subjectResults As ListObject) As Object
    Dim peerMap As Object
    Dim data As Variant
    Dim i As Long
    Dim classKey As String
    Dim item As Variant

    Set peerMap = CreateObject("Scripting.Dictionary")
    If RH_TableHasNoRows(subjectResults) Then
        Set RH_BuildPeerPassMap = peerMap
        Exit Function
    End If

    data = subjectResults.DataBodyRange.Value
    For i = 1 To UBound(data, 1)
        classKey = RH_ClassPeerKey(data(i, RH_TableColumnIndex(subjectResults, "AcademicYear")), _
                                   data(i, RH_TableColumnIndex(subjectResults, "Department")), _
                                   data(i, RH_TableColumnIndex(subjectResults, "ClassName")), _
                                   data(i, RH_TableColumnIndex(subjectResults, "Semester")))
        If peerMap.Exists(classKey) Then
            item = peerMap(classKey)
            item(0) = CDbl(item(0)) + RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "PassPercentage")), 0)
            item(1) = CLng(item(1)) + 1
            peerMap(classKey) = item
        Else
            peerMap.Add classKey, Array(RH_ToDouble(data(i, RH_TableColumnIndex(subjectResults, "PassPercentage")), 0), 1&)
        End If
    Next i

    Set RH_BuildPeerPassMap = peerMap
End Function

Private Function RH_WriteAISection(ByVal ws As Worksheet, ByVal tableName As String, ByVal title As String, _
                                   ByVal startRow As Long, ByVal rows As Collection, ByVal tableStyle As String) As Long
    Dim lo As ListObject

    With ws.Range("A" & startRow & ":R" & startRow)
        .Value = vbNullString
        .Cells(1, 1).Value = title
        .Interior.Color = RGB(218, 232, 226)
        .Font.Bold = True
        .Font.Color = RGB(24, 58, 74)
    End With

    Set lo = RH_EnsureTable(ws, tableName, RH_DefaultHeaders(tableName), "A" & (startRow + 1))
    lo.TableStyle = tableStyle
    RH_AppendRows lo, rows
    RH_WriteAISection = startRow + Application.Max(1, rows.Count) + 5
End Function

Private Sub RH_DrawAIInsightsHeader(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Result Hub AI Insights"
    ws.Range("A2").Value = "Explainable decision-support layer for adaptive feedback, learning gaps, fairness checks, retention risk, and lesson-plan co-creation."
    ws.Range("A3").Value = "These are advisory signals for teachers. They are not final judgments and should be validated with classroom context."
End Sub

Private Sub RH_DrawAIModelHeader(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Result Hub AI Model Plan"
    ws.Range("A2").Value = "Roadmap for extending the Excel prototype into advanced educational AI with model comparison and ethical validation."
    ws.Range("A3").Value = "Use this sheet in the project report to explain future ML/LLM work, benchmark metrics, and fairness controls."
End Sub

Private Sub RH_FormatAIInsightsSheet(ByVal ws As Worksheet)
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(98, 70, 130)
    With ws.Range("A1:R1")
        .Interior.Color = RGB(24, 58, 74)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 18
        .RowHeight = 30
    End With
    With ws.Range("A2:R3")
        .Interior.Color = RGB(235, 241, 245)
        .WrapText = True
    End With
    ws.Range("A:R").ColumnWidth = 16
    ws.Range("P:R").ColumnWidth = 36
    ws.Range("A3:R3").Font.Color = RGB(120, 70, 40)
End Sub

Private Sub RH_FormatAIModelSheet(ByVal ws As Worksheet)
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(45, 89, 150)
    With ws.Range("A1:H1")
        .Interior.Color = RGB(24, 58, 74)
        .Font.Color = vbWhite
        .Font.Bold = True
        .Font.Size = 18
        .RowHeight = 30
    End With
    With ws.Range("A2:H3")
        .Interior.Color = RGB(235, 241, 245)
        .WrapText = True
    End With
    ws.Range("A:H").ColumnWidth = 24
    ws.Range("E:H").ColumnWidth = 32
End Sub

Private Function RH_StudentRiskScore(ByVal percentage As Double, ByVal failedCount As Long, _
                                     ByVal atktCount As Long, ByVal condolenceCount As Long, _
                                     ByVal resultStatus As String) As Double
    Dim score As Double

    Select Case percentage
        Case Is < 40
            score = score + 48
        Case Is < 45
            score = score + 36
        Case Is < 60
            score = score + 20
        Case Is < 75
            score = score + 8
        Case Else
            score = score + 2
    End Select

    score = score + Application.Min(36, failedCount * 12)
    score = score + Application.Min(16, atktCount * 8)
    score = score + Application.Min(12, condolenceCount * 6)

    If InStr(1, resultStatus, "Fail", vbTextCompare) > 0 Then score = score + 12
    If InStr(1, resultStatus, "ATKT", vbTextCompare) > 0 Then score = score + 6
    If score > 100 Then score = 100
    RH_StudentRiskScore = Round(score, 1)
End Function

Private Function RH_RiskBand(ByVal riskScore As Double) As String
    If riskScore >= 70 Then
        RH_RiskBand = "High"
    ElseIf riskScore >= 40 Then
        RH_RiskBand = "Medium"
    Else
        RH_RiskBand = "Low"
    End If
End Function

Private Function RH_GapBand(ByVal severityScore As Double) As String
    If severityScore >= 45 Then
        RH_GapBand = "Critical"
    ElseIf severityScore >= 25 Then
        RH_GapBand = "Watch"
    Else
        RH_GapBand = "Stable"
    End If
End Function

Private Function RH_PrimaryGapText(ByVal studentGapMap As Object, ByVal studentKey As String) As String
    Dim gapInfo As Variant

    If studentGapMap Is Nothing Then
        RH_PrimaryGapText = "No subject-level gap available"
    ElseIf studentGapMap.Exists(studentKey) Then
        gapInfo = studentGapMap(studentKey)
        RH_PrimaryGapText = gapInfo(1) & " (" & gapInfo(0) & ") at " & Format$(CDbl(gapInfo(3)), "0.0") & "%; failed components=" & gapInfo(4)
    Else
        RH_PrimaryGapText = "No subject-level gap available"
    End If
End Function

Private Function RH_RetentionSignal(ByVal riskScore As Double, ByVal failedCount As Long, _
                                    ByVal atktCount As Long, ByVal resultStatus As String) As String
    If riskScore >= 75 Or failedCount >= 4 Then
        RH_RetentionSignal = "Immediate mentoring required"
    ElseIf riskScore >= 45 Or atktCount > 0 Then
        RH_RetentionSignal = "Monitor weekly"
    Else
        RH_RetentionSignal = "Normal follow-up"
    End If
End Function

Private Function RH_StudentIntervention(ByVal riskBand As String, ByVal primaryGap As String) As String
    Select Case riskBand
        Case "High"
            RH_StudentIntervention = "Schedule one-to-one mentoring, assign concept-wise practice for " & primaryGap & ", and review attendance/context."
        Case "Medium"
            RH_StudentIntervention = "Place in small-group revision, give a weekly diagnostic quiz, and track improvement in " & primaryGap & "."
        Case Else
            RH_StudentIntervention = "Continue regular monitoring and provide enrichment or peer-support opportunities."
    End Select
End Function

Private Function RH_LearningGapLabel(ByVal passPct As Double, ByVal failRate As Double, ByVal atktRate As Double) As String
    If passPct < 50 Then
        RH_LearningGapLabel = "Foundational concepts need reteaching"
    ElseIf failRate >= 25 Then
        RH_LearningGapLabel = "Many students near or below passing threshold"
    ElseIf atktRate > 0 Then
        RH_LearningGapLabel = "ATKT cluster suggests targeted recovery practice"
    ElseIf passPct < 75 Then
        RH_LearningGapLabel = "Moderate mastery gap"
    Else
        RH_LearningGapLabel = "No major gap detected"
    End If
End Function

Private Function RH_PedagogicalAdjustment(ByVal gapBand As String, ByVal learningGap As String) As String
    Select Case gapBand
        Case "Critical"
            RH_PedagogicalAdjustment = "Reteach core concepts, use worked examples, split class into remediation groups, and reassess within one week."
        Case "Watch"
            RH_PedagogicalAdjustment = "Use focused revision, peer instruction, and short formative checks tied to " & learningGap & "."
        Case Else
            RH_PedagogicalAdjustment = "Maintain current plan; add enrichment and monitor the next assessment."
    End Select
End Function

Private Function RH_ClassPeerKey(ByVal academicYear As Variant, ByVal department As Variant, _
                                 ByVal className As Variant, ByVal semester As Variant) As String
    RH_ClassPeerKey = RH_CleanText(academicYear) & "|" & RH_CleanText(department) & "|" & _
                      RH_CleanText(className) & "|" & RH_CleanText(semester)
End Function

Private Function RH_PeerAverage(ByVal peerPassMap As Object, ByVal classKey As String, ByVal fallback As Double) As Double
    Dim item As Variant

    If Not peerPassMap Is Nothing Then
        If peerPassMap.Exists(classKey) Then
            item = peerPassMap(classKey)
            If CLng(item(1)) > 0 Then
                RH_PeerAverage = Round(CDbl(item(0)) / CLng(item(1)), 1)
                Exit Function
            End If
        End If
    End If
    RH_PeerAverage = fallback
End Function

Private Function RH_BiasRisk(ByVal appeared As Long, ByVal deviation As Double) As String
    If appeared < 5 Then
        RH_BiasRisk = "Low sample"
    ElseIf Abs(deviation) >= 25 Then
        RH_BiasRisk = "High"
    ElseIf Abs(deviation) >= 15 Then
        RH_BiasRisk = "Medium"
    Else
        RH_BiasRisk = "Low"
    End If
End Function

Private Function RH_BiasExplanation(ByVal biasRisk As String, ByVal passPct As Double, _
                                    ByVal peerAverage As Double, ByVal deviation As Double) As String
    RH_BiasExplanation = "Subject pass percentage is " & Format$(passPct, "0.0") & _
                         "% vs peer average " & Format$(peerAverage, "0.0") & _
                         "%; deviation=" & Format$(deviation, "0.0") & _
                         ". Flag is a review signal, not proof of bias."
End Function

Private Function RH_BiasMitigation(ByVal biasRisk As String) As String
    Select Case biasRisk
        Case "High"
            RH_BiasMitigation = "Review rubric, paper difficulty, moderation samples, and component-wise marks with another faculty member."
        Case "Medium"
            RH_BiasMitigation = "Check component distribution and discuss corrective teaching or moderation if needed."
        Case "Low sample"
            RH_BiasMitigation = "Collect more evidence before making grading fairness conclusions."
        Case Else
            RH_BiasMitigation = "No immediate fairness action; keep monitoring next assessment."
    End Select
End Function

Private Function RH_LessonPlanOutline(ByVal learningGap As String) As String
    RH_LessonPlanOutline = "1. Five-minute diagnostic; 2. Explain misconception; 3. Worked example; 4. Guided practice; 5. Exit ticket linked to " & learningGap & "."
End Function

Private Function RH_LessonPrompt(ByVal subjectName As String, ByVal learningGap As String) As String
    RH_LessonPrompt = "Create a 45-minute lesson plan for " & subjectName & _
                      " targeting: " & learningGap & _
                      ". Include objectives, board work, active-learning task, differentiated support, and a five-question exit ticket."
End Function

Private Function RH_TeacherAction(ByVal riskBand As String) As String
    If riskBand = "High" Then
        RH_TeacherAction = "Meet student, call mentoring cell if needed, assign recovery worksheet, and record progress."
    Else
        RH_TeacherAction = "Add student to revision group, give targeted practice, and review in the next class test."
    End If
End Function

Private Function RH_InclusiveStrategy(ByVal riskBand As String) As String
    If riskBand = "High" Then
        RH_InclusiveStrategy = "Use private feedback, multiple explanation modes, language support, and non-punitive mentoring."
    Else
        RH_InclusiveStrategy = "Use peer learning, short checks for understanding, and flexible practice difficulty."
    End If
End Function

Private Function RH_TableHasNoRows(ByVal lo As ListObject) As Boolean
    If lo Is Nothing Then
        RH_TableHasNoRows = True
    Else
        RH_TableHasNoRows = lo.DataBodyRange Is Nothing
    End If
End Function

Private Sub RH_DeleteAITables(ByVal ws As Worksheet)
    Dim i As Long

    For i = ws.ListObjects.Count To 1 Step -1
        ws.ListObjects(i).Delete
    Next i
End Sub
