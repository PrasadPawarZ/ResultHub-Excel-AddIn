Attribute VB_Name = "modResultHubCharts"
Option Explicit

Public Sub RH_GenerateCharts(Optional ByVal wb As Workbook)
    Dim analysisTable As ListObject
    Dim dashboard As Worksheet
    Dim sourceData As Variant
    Dim rowCount As Long
    Dim i As Long
    Dim chartRange As Range
    Dim pctRange As Range
    Dim chartObject As ChartObject
    Dim idxClass As Long
    Dim idxDistinction As Long
    Dim idxFirst As Long
    Dim idxSecond As Long
    Dim idxPass As Long
    Dim idxFail As Long
    Dim idxATKT As Long
    Dim idxClearPass As Long
    Dim idxWithATKT As Long

    If wb Is Nothing Then Set wb = ActiveWorkbook

    RH_SetBusy True
    On Error GoTo CleanFail

    Set analysisTable = RH_GetTable(wb, RH_TABLE_CLASS_SUMMARY)
    If analysisTable Is Nothing Then
        RH_GenerateAnalysis wb
        Set analysisTable = RH_GetTable(wb, RH_TABLE_CLASS_SUMMARY)
    ElseIf analysisTable.DataBodyRange Is Nothing Then
        RH_GenerateAnalysis wb
        Set analysisTable = RH_GetTable(wb, RH_TABLE_CLASS_SUMMARY)
    End If

    If analysisTable Is Nothing Then
        RH_ShowMessage "No class summary found. Generate analysis first.", vbInformation
        GoTo CleanExit
    End If
    If analysisTable.DataBodyRange Is Nothing Then
        RH_ShowMessage "No class summary found. Generate analysis first.", vbInformation
        GoTo CleanExit
    End If

    Set dashboard = RH_GetOrCreateSheet(wb, RH_DASHBOARD_SHEET)
    RH_ResetDashboard dashboard

    dashboard.Range("A1").Value = "Result Hub Dashboard"
    dashboard.Range("A2").Value = "Generated At"
    dashboard.Range("B2").Value = Now
    dashboard.Range("A1:B2").Font.Bold = True

    sourceData = analysisTable.DataBodyRange.Value
    rowCount = UBound(sourceData, 1)

    idxClass = RH_TableColumnIndex(analysisTable, "Class")
    idxDistinction = RH_TableColumnIndex(analysisTable, "Distinction")
    idxFirst = RH_TableColumnIndex(analysisTable, "First Class")
    idxSecond = RH_TableColumnIndex(analysisTable, "Second Class")
    idxPass = RH_TableColumnIndex(analysisTable, "Pass Class")
    idxFail = RH_TableColumnIndex(analysisTable, "Fail")
    idxATKT = RH_TableColumnIndex(analysisTable, "ATKT")
    idxClearPass = RH_TableColumnIndex(analysisTable, "% Result Clear Pass")
    idxWithATKT = RH_TableColumnIndex(analysisTable, "% Result With ATKT")

    dashboard.Range("A4:G4").Value = Array("Class", "Distinction", "First Class", "Second Class", "Pass Class", "Fail", "ATKT")
    For i = 1 To rowCount
        dashboard.Cells(i + 4, 1).Value = sourceData(i, idxClass)
        dashboard.Cells(i + 4, 2).Value = sourceData(i, idxDistinction)
        dashboard.Cells(i + 4, 3).Value = sourceData(i, idxFirst)
        dashboard.Cells(i + 4, 4).Value = sourceData(i, idxSecond)
        dashboard.Cells(i + 4, 5).Value = sourceData(i, idxPass)
        dashboard.Cells(i + 4, 6).Value = sourceData(i, idxFail)
        dashboard.Cells(i + 4, 7).Value = sourceData(i, idxATKT)
    Next i

    Set chartRange = dashboard.Range("A4:G" & CStr(rowCount + 4))
    Set chartObject = dashboard.ChartObjects.Add(Left:=dashboard.Range("I4").Left, Top:=dashboard.Range("I4").Top, Width:=650, Height:=320)
    With chartObject.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=chartRange
        .HasTitle = True
        .ChartTitle.Text = "Class-wise Result Distribution"
        .Legend.Position = xlLegendPositionBottom
    End With

    dashboard.Range("A" & CStr(rowCount + 8) & ":C" & CStr(rowCount + 8)).Value = Array("Class", "Clear Pass %", "Pass With ATKT %")
    For i = 1 To rowCount
        dashboard.Cells(rowCount + 8 + i, 1).Value = sourceData(i, idxClass)
        dashboard.Cells(rowCount + 8 + i, 2).Value = sourceData(i, idxClearPass)
        dashboard.Cells(rowCount + 8 + i, 3).Value = sourceData(i, idxWithATKT)
    Next i

    Set pctRange = dashboard.Range("A" & CStr(rowCount + 8) & ":C" & CStr(rowCount + 8 + rowCount))
    Set chartObject = dashboard.ChartObjects.Add(Left:=dashboard.Range("I22").Left, Top:=dashboard.Range("I22").Top, Width:=650, Height:=300)
    With chartObject.Chart
        .ChartType = xlLineMarkers
        .SetSourceData Source:=pctRange
        .HasTitle = True
        .ChartTitle.Text = "Clear Pass vs Pass With ATKT"
        .Legend.Position = xlLegendPositionBottom
        .Axes(xlValue).TickLabels.NumberFormat = "0.0"
    End With

    RH_AutoFitUsedRange dashboard
    dashboard.Activate
    RH_LogMessage wb, "Info", "Charts", "Generated dashboard charts from class summary.", wb.Name
    RH_ShowMessage "Dashboard charts generated.", vbInformation

CleanExit:
    RH_SetBusy False
    Exit Sub

CleanFail:
    RH_SetBusy False
    RH_ShowMessage "Chart generation failed: " & Err.Description, vbExclamation
End Sub

Private Sub RH_ResetDashboard(ByVal ws As Worksheet)
    Dim i As Long

    For i = ws.ChartObjects.Count To 1 Step -1
        ws.ChartObjects(i).Delete
    Next i

    For i = ws.ListObjects.Count To 1 Step -1
        ws.ListObjects(i).Delete
    Next i

    ws.Cells.Clear
End Sub
