Attribute VB_Name = "FormatReport"
' Sample macro: formats a raw daily account export into a review-ready report.
' Adapted for demonstration with fictional data (sample-data.csv).
Option Explicit

Sub FormatDailyReport()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    Application.ScreenUpdating = False

    ' Clean, consistent headers
    Dim headers As Variant
    headers = Array("Account ID", "Account Name", "Region", "Orders This Week", _
                    "Units", "Revenue", "Status", "Last Order Date", "Needs Attention")
    Dim c As Long
    For c = LBound(headers) To UBound(headers)
        ws.Cells(1, c + 1).Value = headers(c)
        ws.Cells(1, c + 1).Font.Bold = True
    Next c

    ' Format money and dates
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    ws.Range("F2:F" & lastRow).NumberFormat = "$#,##0.00"
    ws.Range("H2:H" & lastRow).NumberFormat = "yyyy-mm-dd"

    ' Flag rows that need a human look: issues, or no orders this week
    Dim r As Long
    For r = 2 To lastRow
        If ws.Cells(r, "G").Value = "Issue" Or ws.Cells(r, "D").Value = 0 Then
            ws.Cells(r, "I").Value = "Review"
            ws.Rows(r).Interior.Color = RGB(255, 242, 204)
        End If
    Next r

    ws.Columns("A:I").AutoFit
    ws.AutoFilterMode = False
    ws.Range("A1:I" & lastRow).AutoFilter
    ws.FreezePanes = "A2"
    Application.ScreenUpdating = True
    MsgBox "Report formatted: " & lastRow - 1 & " accounts, review rows highlighted."
End Sub
