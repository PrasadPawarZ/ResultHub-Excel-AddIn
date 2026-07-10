Attribute VB_Name = "modResultHubValidation"
Option Explicit

Public Sub RH_LogMessage(ByVal wb As Workbook, ByVal severity As String, ByVal area As String, ByVal message As String, _
                         Optional ByVal sourceWorkbook As String = "", Optional ByVal sourceSheet As String = "", _
                         Optional ByVal sourceRow As Long = 0, Optional ByVal sourceColumn As Long = 0)
    Dim lo As ListObject

    RH_PrepareResultHubWorkbook wb, False
    Set lo = RH_GetTable(wb, RH_TABLE_VALIDATION)
    RH_AppendRow lo, Array(severity, area, message, sourceWorkbook, sourceSheet, sourceRow, sourceColumn, Now)
End Sub

Public Sub RH_ClearValidationLog(Optional ByVal wb As Workbook)
    Dim lo As ListObject

    If wb Is Nothing Then Set wb = ActiveWorkbook
    RH_PrepareResultHubWorkbook wb, False
    Set lo = RH_GetTable(wb, RH_TABLE_VALIDATION)
    If Not lo Is Nothing Then RH_ClearTable lo
End Sub

Public Sub RH_ShowValidationLog(Optional ByVal wb As Workbook)
    If wb Is Nothing Then Set wb = ActiveWorkbook
    RH_PrepareResultHubWorkbook wb, False
    wb.Worksheets(RH_VALIDATION_SHEET).Activate
    RH_AutoFitUsedRange wb.Worksheets(RH_VALIDATION_SHEET)
End Sub
