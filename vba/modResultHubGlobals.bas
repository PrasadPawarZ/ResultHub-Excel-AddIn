Attribute VB_Name = "modResultHubGlobals"
Option Explicit

' Result Hub uses an Excel UI with a structured data engine.
' Raw class sheets are normalized into Excel Tables before analysis.

Public Const RH_ADDIN_NAME As String = "Result Hub"
Public Const RH_CONFIG_SHEET As String = "RH Config"
Public Const RH_SETUP_FORM_SHEET As String = "RH Setup Form"
Public Const RH_SETUP_SHEET As String = "RH Setup"
Public Const RH_MANUAL_IMPORT_SHEET As String = "RH Manual Import"
Public Const RH_DATA_SHEET As String = "RH Data"
Public Const RH_VALIDATION_SHEET As String = "RH Validation Log"
Public Const RH_ANALYSIS_SHEET As String = "RH Analysis"
Public Const RH_DASHBOARD_SHEET As String = "RH Dashboard"
Public Const RH_AI_SHEET As String = "RH AI Insights"
Public Const RH_AI_MODEL_PLAN_SHEET As String = "RH AI Model Plan"

Public Const RH_TABLE_CONFIG As String = "tblRHConfig"
Public Const RH_TABLE_TERM_SUBJECT_COUNTS As String = "tblRHTermSubjectCounts"
Public Const RH_TABLE_PROGRAM As String = "tblRHProgram"
Public Const RH_TABLE_TERMS As String = "tblRHTerms"
Public Const RH_TABLE_SUBJECTS As String = "tblRHSubjects"
Public Const RH_TABLE_TEACHERS As String = "tblRHTeachers"
Public Const RH_TABLE_COMPONENTS As String = "tblRHComponents"
Public Const RH_TABLE_IMPORT_SOURCES As String = "tblRHImportSources"
Public Const RH_TABLE_MANUAL_MARKS As String = "tblRHManualMarks"
Public Const RH_TABLE_STUDENTS As String = "tblRHStudents"
Public Const RH_TABLE_MARKS As String = "tblRHMarks"
Public Const RH_TABLE_STUDENT_RESULTS As String = "tblRHStudentResults"
Public Const RH_TABLE_SUBJECT_RESULTS As String = "tblRHSubjectResults"
Public Const RH_TABLE_VALIDATION As String = "tblRHValidationLog"
Public Const RH_TABLE_CLASS_SUMMARY As String = "tblRHClassSummary"
Public Const RH_TABLE_AI_STUDENT_RISK As String = "tblRHAIStudentRisk"
Public Const RH_TABLE_AI_LEARNING_GAPS As String = "tblRHAILearningGaps"
Public Const RH_TABLE_AI_BIAS_AUDIT As String = "tblRHAIBiasAudit"
Public Const RH_TABLE_AI_LESSON_PLANS As String = "tblRHAILessonPlans"
Public Const RH_TABLE_AI_TEACHER_ACTIONS As String = "tblRHAITeacherActions"
Public Const RH_TABLE_AI_MODEL_ROADMAP As String = "tblRHAIModelRoadmap"
Public Const RH_TABLE_AI_MODEL_BENCHMARKS As String = "tblRHAIModelBenchmarks"

Public gRHRibbon As IRibbonUI
Public gRHDepartment As String
Public gRHSemester As String
Public gRHClassName As String
Public gRHAcademicYear As String
Public gRHSilentMode As Boolean

Public Function RH_DepartmentItems() As Variant
    RH_DepartmentItems = Array( _
        Array("CM", "Computer Technology"), _
        Array("IT", "Information Technology"), _
        Array("ME", "Mechanical Engineering"), _
        Array("CE", "Civil Engineering"), _
        Array("EE", "Electrical Engineering"), _
        Array("CHEM", "Chemical Engineering"), _
        Array("AIML", "Artificial Intelligence and Machine Learning") _
    )
End Function

Public Function RH_DefaultHeaders(ByVal tableName As String) As Variant
    Select Case tableName
        Case RH_TABLE_CONFIG
            RH_DefaultHeaders = Array("Setting", "Value", "Description")
        Case RH_TABLE_TERM_SUBJECT_COUNTS
            RH_DefaultHeaders = Array("YearNo", "TermNo", "TermLabel", "SubjectCount")
        Case RH_TABLE_PROGRAM
            RH_DefaultHeaders = Array("Setting", "Value", "Description")
        Case RH_TABLE_TERMS
            RH_DefaultHeaders = Array("YearNo", "TermNo", "TermLabel", "TermType", "ExpectedSubjects", "IsActive")
        Case RH_TABLE_SUBJECTS
            RH_DefaultHeaders = Array("YearNo", "TermNo", "SubjectCode", "SubjectName", "SubjectType", _
                                      "Credits", "TeacherName", "PassingRule", "ComponentPlan", "IsActive")
        Case RH_TABLE_TEACHERS
            RH_DefaultHeaders = Array("TeacherName", "Department", "Email", "Phone", "Subjects", "IsActive")
        Case RH_TABLE_COMPONENTS
            RH_DefaultHeaders = Array("SubjectCode", "Component", "MaxMarks", "PassMarks", "WeightPercent", "IsRequired")
        Case RH_TABLE_IMPORT_SOURCES
            RH_DefaultHeaders = Array("ImportMode", "SupportedInput", "BestFor", "Notes")
        Case RH_TABLE_MANUAL_MARKS
            RH_DefaultHeaders = Array("AcademicYear", "Department", "ClassName", "Semester", "RollNo", _
                                      "EnrollmentNo", "StudentName", "SeatNo", "SubjectCode", "SubjectName", _
                                      "TeacherName", "Component", "MaxMarks", "ObtainedMarks", "StatusText")
        Case RH_TABLE_STUDENTS
            RH_DefaultHeaders = Array("StudentKey", "AcademicYear", "Department", "ClassName", "Semester", _
                                      "RollNo", "EnrollmentNo", "StudentName", "SeatNo", "SourceWorkbook", "SourceSheet")
        Case RH_TABLE_MARKS
            RH_DefaultHeaders = Array("StudentKey", "AcademicYear", "Department", "ClassName", "Semester", _
                                      "RollNo", "EnrollmentNo", "StudentName", "SubjectCode", "SubjectName", _
                                      "TeacherName", "Component", "MaxMarks", "ObtainedMarks", "StatusText", "IsPass", _
                                      "IsFail", "IsATKT", "IsCondolence", "SourceSheet", "SourceRow", "SourceColumn")
        Case RH_TABLE_STUDENT_RESULTS
            RH_DefaultHeaders = Array("StudentKey", "AcademicYear", "Department", "ClassName", "Semester", _
                                      "RollNo", "EnrollmentNo", "StudentName", "SeatNo", "TotalMarks", _
                                      "MaxMarks", "Percentage", "FailedComponents", "ATKTComponents", _
                                      "CondolenceComponents", "ResultCategory", "ResultStatus")
        Case RH_TABLE_SUBJECT_RESULTS
            RH_DefaultHeaders = Array("AcademicYear", "Department", "ClassName", "Semester", "SubjectCode", _
                                      "SubjectName", "TeacherName", "Appeared", "Pass", "Fail", "ATKT", "PassPercentage", _
                                      "HighestPercentage", "Topper")
        Case RH_TABLE_VALIDATION
            RH_DefaultHeaders = Array("Severity", "Area", "Message", "SourceWorkbook", "SourceSheet", _
                                      "SourceRow", "SourceColumn", "CreatedAt")
        Case RH_TABLE_AI_STUDENT_RISK
            RH_DefaultHeaders = Array("AcademicYear", "Department", "ClassName", "Semester", "StudentKey", _
                                      "RollNo", "EnrollmentNo", "StudentName", "Percentage", "FailedComponents", _
                                      "ATKTComponents", "CondolenceComponents", "RiskScore", "RiskBand", _
                                      "RetentionSignal", "PrimaryGap", "RecommendedIntervention", "ExplainabilityFactors")
        Case RH_TABLE_AI_LEARNING_GAPS
            RH_DefaultHeaders = Array("AcademicYear", "Department", "ClassName", "Semester", "SubjectCode", _
                                      "SubjectName", "TeacherName", "Appeared", "PassPercentage", "FailRate", _
                                      "ATKTRate", "GapSeverityScore", "GapBand", "LearningGap", "PedagogicalAdjustment")
        Case RH_TABLE_AI_BIAS_AUDIT
            RH_DefaultHeaders = Array("AcademicYear", "Department", "ClassName", "Semester", "SubjectCode", _
                                      "SubjectName", "TeacherName", "Appeared", "PassPercentage", _
                                      "PeerAveragePassPercentage", "Deviation", "BiasRisk", "XAIExplanation", _
                                      "MitigationAction")
        Case RH_TABLE_AI_LESSON_PLANS
            RH_DefaultHeaders = Array("AcademicYear", "Department", "ClassName", "Semester", "SubjectCode", _
                                      "SubjectName", "LearningGap", "LessonPlanOutline", "GenerativeAIPrompt", _
                                      "ABTestMetric")
        Case RH_TABLE_AI_TEACHER_ACTIONS
            RH_DefaultHeaders = Array("StudentKey", "StudentName", "ClassName", "Semester", "RiskBand", _
                                      "RiskScore", "PrimaryGap", "TeacherAction", "InclusiveStrategy", _
                                      "FollowUpDate", "Evidence")
        Case RH_TABLE_AI_MODEL_ROADMAP
            RH_DefaultHeaders = Array("ProjectIdea", "ResultHubFeature", "BaselineModel", "AdvancedModel", _
                                      "DataNeeded", "Metrics", "EthicalCheck", "ImplementationStatus")
        Case RH_TABLE_AI_MODEL_BENCHMARKS
            RH_DefaultHeaders = Array("UseCase", "TraditionalBaseline", "AdvancedModel", "AccuracyMetrics", _
                                      "FairnessMetrics", "ComputeNotes")
        Case Else
            RH_DefaultHeaders = Array("Value")
    End Select
End Function

Public Sub RH_LoadDefaults()
    If Len(gRHDepartment) = 0 Then gRHDepartment = "CM"
    If Len(gRHSemester) = 0 Then gRHSemester = "1"
    If Len(gRHClassName) = 0 Then gRHClassName = "I"
    If Len(gRHAcademicYear) = 0 Then gRHAcademicYear = CStr(Year(Date) - 1) & "-" & Right$(CStr(Year(Date)), 2)
End Sub
