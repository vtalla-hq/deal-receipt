Attribute VB_Name = "Scenarios"
Option Explicit

' Runs the whole model once for each scenario and lays the results out on one printable page.
' The Scenarios sheet has the same table as an Excel data table. This is a second route to the
' numbers, and it also records whether every check passed in each scenario.
Public Sub RunScenarios()
    Dim model As Workbook, out As Worksheet, list As Worksheet
    Dim original As Variant, source As Long, target As Long, failed As String

    Set model = ThisWorkbook
    Set list = model.Worksheets("Scenarios")
    original = model.Names("scenario").RefersToRange.Value

    Application.ScreenUpdating = False
    On Error GoTo Restore
    Set out = SummarySheet(model)
    target = 5

    For source = 1 To list.UsedRange.Rows.Count
        If VarType(list.Cells(source, 1).Value) = vbDouble Then
            model.Names("scenario").RefersToRange.Value = list.Cells(source, 1).Value
            Application.Calculate
            out.Cells(target, 1).Value = list.Cells(source, 2).Value
            out.Cells(target, 2).Value = Lookup("Accretion", "accretion", "2022E")
            out.Cells(target, 3).Value = Lookup("Accretion", "accretion", "2023E")
            out.Cells(target, 4).Value = Lookup("Accretion", "accretion", "2024E")
            out.Cells(target, 5).Value = Lookup("ProForma", "leverage_closing", "")
            out.Cells(target, 6).Value = Lookup("ProForma", "leverage", "2024E")
            out.Cells(target, 7).Value = Lookup("Returns", "net_value", "")
            out.Cells(target, 8).Value = Lookup("Returns", "return_on_deal", "2024E")
            out.Cells(target, 9).Value = Lookup("Returns", "cost_of_capital", "2024E")
            out.Cells(target, 10).Value = IIf(Lookup("Checks", "all_checks", "pass") = 1, "pass", "FAIL")
            target = target + 1
        End If
    Next source

    FormatSummary out, target - 1

Restore:
    If Err.Number <> 0 Then failed = Err.Description
    ' Always hand the workbook back on the scenario it was on.
    On Error GoTo 0
    model.Names("scenario").RefersToRange.Value = original
    Application.Calculate
    Application.ScreenUpdating = True
    If failed <> "" Then Err.Raise vbObjectError + 1, "RunScenarios", failed
End Sub

' Finds a number by the row id in column A and the year in row 4. No year means the value in column D.
Private Function Lookup(sheetName As String, rowId As String, year As String) As Variant
    Dim sheet As Worksheet, r As Variant, c As Variant
    Set sheet = ThisWorkbook.Worksheets(sheetName)
    r = Application.Match(rowId, sheet.Columns(1), 0)
    c = 4
    If year <> "" Then c = Application.Match(year, sheet.Rows(4), 0)
    If IsError(r) Or IsError(c) Then
        Err.Raise vbObjectError + 2, "Lookup", "No " & rowId & " " & year & " on " & sheetName
    End If
    Lookup = sheet.Cells(r, c).Value
End Function

Private Function SummarySheet(model As Workbook) As Worksheet
    Dim sheet As Worksheet
    For Each sheet In model.Worksheets
        If sheet.Name = "Summary" Then Set SummarySheet = sheet
    Next sheet
    If SummarySheet Is Nothing Then
        Set SummarySheet = model.Worksheets.Add(After:=model.Worksheets(model.Worksheets.Count))
        SummarySheet.Name = "Summary"
    End If
    SummarySheet.Cells.Clear
End Function

Private Sub FormatSummary(out As Worksheet, lastRow As Long)
    out.Range("A1").Value = "Rogers buys Shaw: every scenario on one page"
    out.Range("A2").Value = "Announcement-day model. Values written by the RunScenarios macro. Not investment advice."
    out.Range("A4:J4").Value = Array("Scenario", "Accretion 2022E", "Accretion 2023E", "Accretion 2024E", _
        "Leverage at closing", "Leverage 2024E", "Net value (CAD millions)", "Return on the deal 2024E", _
        "Cost of capital", "Checks")
    out.Cells.Font.Name = "Arial"
    out.Cells.Font.Size = 10
    out.Range("A1").Font.Size = 14
    out.Range("A1,A4:J4").Font.Bold = True
    out.Range("A4:J4").WrapText = True
    out.Range("A4:J4").Borders(xlEdgeBottom).LineStyle = xlContinuous
    out.Range("B4:J" & lastRow).HorizontalAlignment = xlRight
    out.Range("B5:D" & lastRow).NumberFormat = "0.0%;(0.0%)"
    out.Range("E5:F" & lastRow).NumberFormat = "0.0""x"""
    out.Range("G5:G" & lastRow).NumberFormat = "#,##0;(#,##0)"
    out.Range("H5:I" & lastRow).NumberFormat = "0.0%"
    out.Columns("A").ColumnWidth = 24
    out.Columns("B:J").ColumnWidth = 12
    With out.PageSetup
        .Orientation = xlLandscape
        .PrintArea = "$A$1:$J$" & lastRow
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
End Sub
