Attribute VB_Name = "FormatWeeklySummary"
Option Explicit

' =====================================================================
' FormatWeeklySummary
' Formats the "Weekly Summary" sheet in one click:
'   - bold, filled header row with frozen panes and a filter
'   - number formats picked by header name (dates, counts, money, %)
'   - negative profit shown in red
'   - autofit columns
'   - a "Last formatted" date stamp to the right of the table
' How to use: Alt+F11 > File > Import File > this .bas file,
' then Alt+F8 > FormatWeeklySummary > Run. Save as .xlsm.
' =====================================================================
Public Sub FormatWeeklySummary()
    Const SHEET_NAME As String = "Weekly Summary"

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_NAME)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "Sheet '" & SHEET_NAME & "' not found.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    Dim lastRow As Long, lastCol As Long, c As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastRow < 2 Then
        Application.ScreenUpdating = True
        MsgBox "No data rows found under the header.", vbExclamation
        Exit Sub
    End If

    ' 1. Header row
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .HorizontalAlignment = xlCenter
    End With

    ' 2. Number formats, chosen by the header text
    Dim header As String, body As Range
    For c = 1 To lastCol
        header = LCase(Trim(ws.Cells(1, c).Value))
        Set body = ws.Range(ws.Cells(2, c), ws.Cells(lastRow, c))
        Select Case True
            Case InStr(header, "week") > 0 Or InStr(header, "date") > 0
                body.NumberFormat = "dd-mmm-yyyy"
            Case InStr(header, "margin") > 0 Or InStr(header, "%") > 0
                body.NumberFormat = "0.0%;[Red]-0.0%"
            Case InStr(header, "profit") > 0
                body.NumberFormat = "$#,##0.00;[Red]-$#,##0.00"
            Case InStr(header, "sales") > 0
                body.NumberFormat = "$#,##0.00"
            Case InStr(header, "order") > 0 Or InStr(header, "qty") > 0
                body.NumberFormat = "#,##0"
        End Select
    Next c

    ' 3. Light borders, filter, frozen header
    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(217, 217, 217)
    End With
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).AutoFilter
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True

    ' 4. Date stamp two columns to the right of the table
    With ws.Cells(1, lastCol + 2)
        .Value = "Last formatted:"
        .Font.Bold = True
    End With
    With ws.Cells(1, lastCol + 3)
        .Value = Now
        .NumberFormat = "dd-mmm-yyyy hh:mm"
    End With

    ' 5. Autofit everything we touched
    ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol + 3)).Columns.AutoFit

    Application.ScreenUpdating = True
    MsgBox "Weekly Summary formatted: " & (lastRow - 1) & " rows.", vbInformation
End Sub
