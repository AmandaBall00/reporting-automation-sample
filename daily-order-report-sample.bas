Attribute VB_Name = "DailyOrderReportSample"
Option Explicit

' Sample version with made-up names and paths.
' Workflow: Salesforce order report arrives by email at 5am,
' Power Automate saves it to Incoming, scheduled task runs this
' macro at 8am to format, enrich, save to Processed, archive raw CSV.

Sub RunDailyClientProcess()

    Const BaseFolder As String = "C:\SampleReports\ClientReports\"
    Const IncomingFolder As String = BaseFolder & "Incoming\"
    Const ProcessedFolder As String = BaseFolder & "Processed\"
    Const ArchiveFolder As String = BaseFolder & "Archive\"
    Const RosterPath As String = BaseFolder & "Employee Roster Sample.xlsx"
    Const RosterSheetName As String = "Client Master Roster"

    Dim csvPath As String, processedPath As String, archivePath As String, baseName As String
    Dim wbSrc As Workbook, wsSrc As Worksheet
    Dim wbOut As Workbook, wsOut As Worksheet
    Dim wbRoster As Workbook, wsRoster As Worksheet
    Dim headerRow As Long, lastSrcRow As Long, lastRosterRow As Long
    Dim lastOutRow As Long, lastOutCol As Long, outRow As Long, i As Long, j As Long
    Dim srcHeaders As Object, rosterDict As Object, outputHeaders As Variant
    Dim rawHeader As String, cleanHeader As String, empID As String, classValue As String
    Dim employeeIDSourceCol As Long, employeeIDOutCol As Long, helperCol As Long, srcCol As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False

    ReDim outputHeaders(0 To 24)
    outputHeaders(0) = "Sales Order"
    outputHeaders(1) = "Internal Order Number"
    outputHeaders(2) = "Program Name"
    outputHeaders(3) = "Class"
    outputHeaders(4) = "Employee ID Count"
    outputHeaders(5) = "Employee ID"
    outputHeaders(6) = "Bill To Contact"
    outputHeaders(7) = "Ship To Contact"
    outputHeaders(8) = "Created Date"
    outputHeaders(9) = "Backorder Date"
    outputHeaders(10) = "Shipped Date"
    outputHeaders(11) = "Shipping Address"
    outputHeaders(12) = "Ship To City"
    outputHeaders(13) = "Ship To State"
    outputHeaders(14) = "Ship To Zip"
    outputHeaders(15) = "Product"
    outputHeaders(16) = "SKU"
    outputHeaders(17) = "Product Description"
    outputHeaders(18) = "Size"
    outputHeaders(19) = "Hem"
    outputHeaders(20) = "Product Qty"
    outputHeaders(21) = "Shipped Qty"
    outputHeaders(22) = "Fulfillment Status"
    outputHeaders(23) = "Tracking Number"
    outputHeaders(24) = "Item Status"
    helperCol = 5
    employeeIDOutCol = 6

    csvPath = GetNewestFile(IncomingFolder, "*.csv")
    If csvPath = "" Then
        MsgBox "No CSV report found in Incoming folder.", vbExclamation
        GoTo CleanExit
    End If
    If Dir(RosterPath) = "" Then
        MsgBox "Employee roster was not found in the reports folder.", vbCritical
        GoTo CleanExit
    End If

    Set wbSrc = Workbooks.Open(fileName:=csvPath)
    Set wsSrc = wbSrc.Worksheets(1)
    headerRow = FindHeaderRow(wsSrc, "Employee ID", 50)
    If headerRow = 0 Then
        MsgBox "Could not find Employee ID header in the CSV.", vbCritical
        GoTo CleanExit
    End If
    If headerRow > 1 Then wsSrc.Rows("1:" & headerRow - 1).Delete

    Set srcHeaders = CreateObject("Scripting.Dictionary")
    srcHeaders.CompareMode = vbTextCompare
    For i = 1 To wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column
        rawHeader = Trim(CStr(wsSrc.Cells(1, i).Value))
        cleanHeader = NormalizeHeader(rawHeader)
        If cleanHeader <> "" And Not srcHeaders.Exists(cleanHeader) Then
            srcHeaders.Add cleanHeader, i
        End If
    Next i
    If Not srcHeaders.Exists("Employee ID") Then
        MsgBox "Employee ID column was not found after header cleanup.", vbCritical
        GoTo CleanExit
    End If
    employeeIDSourceCol = srcHeaders("Employee ID")

    Set wbRoster = Workbooks.Open(fileName:=RosterPath, ReadOnly:=True)
    Set wsRoster = wbRoster.Worksheets(RosterSheetName)
    Set rosterDict = CreateObject("Scripting.Dictionary")
    rosterDict.CompareMode = vbTextCompare
    lastRosterRow = wsRoster.Cells(wsRoster.Rows.Count, "B").End(xlUp).Row
    For i = 2 To lastRosterRow
        empID = CleanID(wsRoster.Cells(i, "B").Value)
        classValue = Trim(CStr(wsRoster.Cells(i, "C").Value))
        If empID <> "" And Not rosterDict.Exists(empID) Then rosterDict.Add empID, classValue
    Next i

    Set wbOut = Workbooks.Add
    Set wsOut = wbOut.Worksheets(1)
    wsOut.Name = "Processed Report"
    For j = LBound(outputHeaders) To UBound(outputHeaders)
        wsOut.Cells(1, j + 1).Value = outputHeaders(j)
    Next j
    wsOut.Columns(24).NumberFormat = "@"

    lastSrcRow = wsSrc.Cells(wsSrc.Rows.Count, employeeIDSourceCol).End(xlUp).Row
    outRow = 2
    For i = 2 To lastSrcRow
        empID = CleanID(wsSrc.Cells(i, employeeIDSourceCol).Value)
        If empID <> "" Then
            For j = LBound(outputHeaders) To UBound(outputHeaders)
                cleanHeader = CStr(outputHeaders(j))
                Select Case cleanHeader
                    Case "Employee ID Count"
                        wsOut.Cells(outRow, j + 1).Value = ""
                    Case "Class"
                        If rosterDict.Exists(empID) Then
                            wsOut.Cells(outRow, j + 1).Value = rosterDict(empID)
                        Else
                            wsOut.Cells(outRow, j + 1).Value = "Not Found"
                        End If
                    Case "Sales Order"
                        If srcHeaders.Exists(cleanHeader) Then
                            srcCol = srcHeaders(cleanHeader)
                            wsOut.Cells(outRow, j + 1).Value = Right(CStr(wsSrc.Cells(i, srcCol).Value), 8)
                        End If
                    Case "Tracking Number"
                        If srcHeaders.Exists(cleanHeader) Then
                            srcCol = srcHeaders(cleanHeader)
                            wsOut.Cells(outRow, j + 1).NumberFormat = "@"
                            wsOut.Cells(outRow, j + 1).Value = SafeTrackingNumber(wsSrc.Cells(i, srcCol).Value)
                        End If
                    Case Else
                        If srcHeaders.Exists(cleanHeader) Then
                            srcCol = srcHeaders(cleanHeader)
                            wsOut.Cells(outRow, j + 1).Value = wsSrc.Cells(i, srcCol).Value
                        End If
                End Select
            Next j
            outRow = outRow + 1
        End If
    Next i

    lastOutRow = wsOut.Cells(wsOut.Rows.Count, employeeIDOutCol).End(xlUp).Row
    lastOutCol = wsOut.Cells(1, wsOut.Columns.Count).End(xlToLeft).Column
    If lastOutRow > 2 Then
        With wsOut.Sort
            .SortFields.Clear
            .SortFields.Add Key:=wsOut.Range(wsOut.Cells(2, employeeIDOutCol), wsOut.Cells(lastOutRow, employeeIDOutCol)), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortTextAsNumbers
            .SetRange wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(lastOutRow, lastOutCol))
            .Header = xlYes
            .Apply
        End With
    End If

    AddEmployeeCountRows wsOut, helperCol, employeeIDOutCol
    HighlightCountRows wsOut, helperCol
    wsOut.Columns(helperCol).Delete
    FormatProcessedReport wsOut

    baseName = GetBaseFileName(csvPath)
    processedPath = GetUniquePath(ProcessedFolder & baseName & "_Processed.xlsx")
    wbOut.SaveAs fileName:=processedPath, FileFormat:=xlOpenXMLWorkbook
    wbOut.Close SaveChanges:=False: Set wbOut = Nothing
    wbRoster.Close SaveChanges:=False: Set wbRoster = Nothing
    wbSrc.Close SaveChanges:=False: Set wbSrc = Nothing

    archivePath = GetUniquePath(ArchiveFolder & baseName & ".csv")
    FileCopy csvPath, archivePath
    Kill csvPath
    MsgBox "Client report processed successfully!" & vbCrLf & vbCrLf & processedPath, vbInformation

CleanExit:
    On Error Resume Next
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    If Not wbRoster Is Nothing Then wbRoster.Close SaveChanges:=False
    If Not wbSrc Is Nothing Then wbSrc.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Exit Sub
ErrHandler:
    MsgBox "Error: " & Err.Description, vbCritical
    Resume CleanExit
End Sub

Private Sub AddEmployeeCountRows(ByVal ws As Worksheet, ByVal helperCol As Long, ByVal employeeIDCol As Long)
    Dim lastRow As Long, r As Long, currentID As String, nextID As String
    Dim groupCount As Long, grandCount As Long
    lastRow = ws.Cells(ws.Rows.Count, employeeIDCol).End(xlUp).Row
    If lastRow < 2 Then Exit Sub
    r = 2
    Do While r <= lastRow
        currentID = CleanID(ws.Cells(r, employeeIDCol).Value)
        groupCount = 0
        Do While r <= lastRow
            nextID = CleanID(ws.Cells(r, employeeIDCol).Value)
            If nextID <> currentID Then Exit Do
            groupCount = groupCount + 1
            r = r + 1
        Loop
        ws.Rows(r).Insert Shift:=xlDown
        ws.Cells(r, helperCol).Value = currentID & " Count"
        ws.Cells(r, employeeIDCol).Value = groupCount
        grandCount = grandCount + groupCount
        lastRow = lastRow + 1
        r = r + 1
    Loop
    lastRow = LastUsedRow(ws) + 1
    ws.Cells(lastRow, helperCol).Value = "Grand Count"
    ws.Cells(lastRow, employeeIDCol).Value = grandCount
End Sub

Private Sub HighlightCountRows(ByVal ws As Worksheet, ByVal helperCol As Long)
    Dim lastRow As Long, lastCol As Long, r As Long, helperText As String
    lastRow = LastUsedRow(ws)
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For r = 2 To lastRow
        helperText = Trim(CStr(ws.Cells(r, helperCol).Value))
        If InStr(1, helperText, "Count", vbTextCompare) > 0 Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).Interior.Color = RGB(217, 217, 217)
            ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol)).Font.Bold = True
        End If
    Next r
End Sub

Private Sub FormatProcessedReport(ByVal ws As Worksheet)
    Dim lastCol As Long, lastRow As Long, trackingCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    lastRow = LastUsedRow(ws)
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Borders.LineStyle = xlContinuous
    End With
    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
        .Borders.LineStyle = xlContinuous
        .VerticalAlignment = xlCenter
    End With
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).AutoFilter
    trackingCol = FindColumnByHeader(ws, "Tracking Number")
    If trackingCol > 0 Then ws.Columns(trackingCol).NumberFormat = "@"
    ws.Columns.AutoFit
    ws.Rows(1).AutoFit
End Sub

Private Function NormalizeHeader(ByVal headerText As String) As String
    Dim h As String
    h = Trim(headerText)
    h = Replace(h, Chr(160), " ")
    h = Application.WorksheetFunction.Trim(h)
    Select Case h
        Case "Sales Order: Sales Order": NormalizeHeader = "Sales Order"
        Case "Internal Order Number", "Order Number": NormalizeHeader = "Internal Order Number"
        Case "Sales Order: Created Date": NormalizeHeader = "Created Date"
        Case "Ship To State/Province": NormalizeHeader = "Ship To State"
        Case "Ship To Zip/Postal Code": NormalizeHeader = "Ship To Zip"
        Case "Sales Order Line: Product": NormalizeHeader = "Product"
        Case "SKU Number": NormalizeHeader = "SKU"
        Case "Sales Order Line: Product Description": NormalizeHeader = "Product Description"
        Case "Sales Order Line: Size": NormalizeHeader = "Size"
        Case "Sales Hem Length": NormalizeHeader = "Hem"
        Case "Product Qty": NormalizeHeader = "Product Qty"
        Case "Sales Order Line: Shipped Quantity": NormalizeHeader = "Shipped Qty"
        Case "Fulfillment Item Status Description": NormalizeHeader = "Fulfillment Status"
        Case "Fulfillment Item Status": NormalizeHeader = "Item Status"
        Case Else: NormalizeHeader = h
    End Select
End Function

Private Function SafeTrackingNumber(ByVal valueIn As Variant) As String
    If IsError(valueIn) Or IsEmpty(valueIn) Then Exit Function
    If Trim(CStr(valueIn)) = "" Then Exit Function
    If IsNumeric(valueIn) Then
        SafeTrackingNumber = Format(valueIn, "0")
    Else
        SafeTrackingNumber = Trim(CStr(valueIn))
    End If
End Function

Private Function GetNewestFile(ByVal folderPath As String, ByVal filePattern As String) As String
    Dim fileName As String, latestFile As String, latestDate As Date, fullPath As String
    If Right(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    fileName = Dir(folderPath & filePattern)
    Do While fileName <> ""
        fullPath = folderPath & fileName
        If Left(fileName, 2) <> "~$" And FileDateTime(fullPath) > latestDate Then
            latestDate = FileDateTime(fullPath)
            latestFile = fullPath
        End If
        fileName = Dir()
    Loop
    GetNewestFile = latestFile
End Function

Private Function FindHeaderRow(ByVal ws As Worksheet, ByVal headerName As String, ByVal searchRows As Long) As Long
    Dim r As Long, c As Long, lastCol As Long
    For r = 1 To searchRows
        lastCol = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastCol
            If Trim(CStr(ws.Cells(r, c).Value)) = headerName Then
                FindHeaderRow = r
                Exit Function
            End If
        Next c
    Next r
End Function

Private Function CleanID(ByVal valueIn As Variant) As String
    Dim temp As String
    temp = Trim(CStr(valueIn))
    temp = Replace(temp, Chr(160), "")
    temp = Replace(temp, " ", "")
    If Right(temp, 2) = ".0" Then temp = Left(temp, Len(temp) - 2)
    CleanID = temp
End Function

Private Function GetBaseFileName(ByVal fullPath As String) As String
    Dim fileName As String, dotPosition As Long
    fileName = Mid(fullPath, InStrRev(fullPath, "\") + 1)
    dotPosition = InStrRev(fileName, ".")
    If dotPosition > 0 Then
        GetBaseFileName = Left(fileName, dotPosition - 1)
    Else
        GetBaseFileName = fileName
    End If
End Function

Private Function GetUniquePath(ByVal filePath As String) As String
    Dim folderPart As String, filePart As String, basePart As String, extPart As String
    Dim dotPosition As Long, i As Long
    If Dir(filePath) = "" Then
        GetUniquePath = filePath
        Exit Function
    End If
    folderPart = Left(filePath, InStrRev(filePath, "\"))
    filePart = Mid(filePath, InStrRev(filePath, "\") + 1)
    dotPosition = InStrRev(filePart, ".")
    If dotPosition > 0 Then
        basePart = Left(filePart, dotPosition - 1)
        extPart = Mid(filePart, dotPosition)
    Else
        basePart = filePart
    End If
    i = 1
    Do While Dir(folderPart & basePart & "_" & i & extPart) <> ""
        i = i + 1
    Loop
    GetUniquePath = folderPart & basePart & "_" & i & extPart
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Cells.Find(What:="*", After:=ws.Range("A1"), LookIn:=xlFormulas, _
        LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If lastCell Is Nothing Then LastUsedRow = 1 Else LastUsedRow = lastCell.Row
End Function

Private Function FindColumnByHeader(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim c As Long, lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If Trim(CStr(ws.Cells(1, c).Value)) = headerText Then
            FindColumnByHeader = c
            Exit Function
        End If
    Next c
End Function
