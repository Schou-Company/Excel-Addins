Attribute VB_Name = "jyskClaims"
Option Explicit
'
' "Claims: JYSK" button (ThisWorkbook.formatClaimsJysk).
'
' Input: the active workbook is a JYSK "Claims Settlement Report" with the sheet "Claims % Report"
' (title and time period on top, a header row with "Article", an "Overall result" line, a units
' line, then one line per article). Lines without an Article are left out, and so are lines where
' "Cost Covered by Supplier" is 0 or empty (nothing to claim from the supplier).
'
' 1. The user is sent to the NetSuite saved search 4136 (SAVED_SEARCH_URL_JYSK), exports it and picks
'    the exported file (see claimsShared). Used from it: sku_reference_schou, Preferred Vendor
'    (Schou DK) and item_responsible.
' 2. Sheet "transformed overview": all claim lines as a table. Article is split at the first space
'    into Item Number and Description (both trimmed). The item is looked up as "I" & number, and
'    when that is not in the export, as "J" & number (inactive JYSK items). Item Number shows the
'    number that was found ("I" & number when neither is found). "NetSuite Preferred Vendor ID",
'    "NetSuite Preferred Vendor Name" (the preferred vendor split at the first space) and
'    "Item Responsible" are added after Manufacturer.
' 3. One sheet per preferred vendor, named after the vendor ID without "/" (VEN/105552 becomes
'    VEN105552): vendor, time period and totals on top, the vendor's claim lines as a table below.
' 4. Sheet "No vendor": lines whose item is not in the export, or has no preferred vendor.
'
' Running it again replaces the sheets of the earlier run. Nothing is saved.

Private Const MSG_TITLE As String = "Claims: JYSK"

' Lines where this column is 0 or empty are left out (overview, vendor sheets and "No vendor")
Private Const SKIP_IF_ZERO_HEADER As String = "Cost Covered by Supplier"

Private Const SOURCE_SHEET As String = "Claims % Report"
Private Const OVERVIEW_SHEET As String = "transformed overview"
Private Const NO_VENDOR_SHEET As String = "No vendor"
Private Const OVERVIEW_TABLE As String = "tblClaimsOverview"
Private Const NO_VENDOR_TABLE As String = "tblNoVendor"

' Columns of the NetSuite export (sku_reference_schou is the key, see claimsShared)
Private Const NS_VENDOR_HEADER As String = "Preferred Vendor"
Private Const NS_RESPONSIBLE_HEADER As String = "item_responsible"

' Columns of the claims report, and the new columns
Private Const ARTICLE_HEADER As String = "Article"
Private Const MANUFACTURER_HEADER As String = "Manufacturer"
Private Const VENDOR_ID_HEADER As String = "NetSuite Preferred Vendor ID"
Private Const VENDOR_NAME_HEADER As String = "NetSuite Preferred Vendor Name"
Private Const RESPONSIBLE_HEADER As String = "Item Responsible"
Private Const ITEM_NUMBER_HEADER As String = "Item Number"
Private Const DESCRIPTION_HEADER As String = "Description"

Private Const HEADER_SEARCH_ROWS As Long = 20     ' header rows are looked for in the first rows
Private Const SUMMARY_LABEL_ROW As Long = 4       ' vendor sheets: totals in rows 4-5, table from row 7
Private Const TABLE_HEADER_ROW As Long = 7
Private Const MIN_SUMMARY_WIDTH As Double = 16    ' vendor sheets: columns that hold the totals

' How a claim line's item was found in the export
Private Const NOT_FOUND As Long = 0
Private Const FOUND_I As Long = 1
Private Const FOUND_J As Long = 2

Public Sub RunJyskClaims()
    Dim wb As Workbook
    Dim itemFile As String
    Dim summary As String

    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        MsgBox "Open the JYSK Claims Settlement Report first.", vbExclamation, MSG_TITLE
        Exit Sub
    End If
    If Not SheetExists(wb, SOURCE_SHEET) Then
        MsgBox "The active workbook has no sheet named '" & SOURCE_SHEET & "'." & vbCrLf & vbCrLf & _
               "Open the JYSK Claims Settlement Report and try again.", vbExclamation, MSG_TITLE
        Exit Sub
    End If
    If HasEarlierOutput(wb) Then
        If MsgBox("This workbook already has sheets from an earlier run ('" & OVERVIEW_SHEET & "', '" & _
                  NO_VENDOR_SHEET & "' and/or VEN... vendor sheets)." & vbCrLf & vbCrLf & _
                  "They will be deleted and created again. Continue?", vbYesNo + vbQuestion, MSG_TITLE) = vbNo Then Exit Sub
    End If

    itemFile = AskForItemExport(MSG_TITLE, SAVED_SEARCH_URL_JYSK)
    If itemFile = "" Then Exit Sub

    On Error GoTo Failed
    summary = ProcessJyskClaims(wb.Name, itemFile)
    MsgBox summary, vbInformation, MSG_TITLE
    Exit Sub

Failed:
    MsgBox "The JYSK claims could not be processed." & vbCrLf & vbCrLf & Err.Description, vbExclamation, MSG_TITLE
End Sub

' Does the whole transformation without asking anything (also used for testing).
' Returns the text for the message at the end.
Public Function ProcessJyskClaims(ByVal claimsWorkbookName As String, ByVal itemFile As String) As String
    Dim wb As Workbook
    Dim oldScreenUpdating As Boolean
    Dim oldAlerts As Boolean
    Dim oldCalculation As XlCalculation
    Dim stage As String
    Dim errorText As String

    ' Claim lines (source)
    Dim srcHeaders() As String
    Dim srcLines As Variant
    Dim srcFormats() As String
    Dim timePeriod As String

    ' NetSuite items: key = item number, value = Array(preferred vendor, item responsible)
    Dim items As Object

    ' Transformed lines
    Dim outHeaders() As String
    Dim outLines As Variant
    Dim outFormats() As String
    Dim vendorCol As Long
    Dim vendorNameCol As Long
    Dim foundAs() As Long

    Dim groups As Object
    Dim groupRows As Collection
    Dim noVendorRows As Collection
    Dim vendorIds As Variant
    Dim i As Long
    Dim countI As Long, countJ As Long, countNone As Long, countNoVendor As Long
    Dim countSkipped As Long

    Set wb = Workbooks(claimsWorkbookName)
    oldScreenUpdating = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldCalculation = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    On Error GoTo Failed

    stage = "reading sheet '" & SOURCE_SHEET & "'"
    Application.StatusBar = MSG_TITLE & ": reading the claims..."
    ReadClaims wb.Worksheets(SOURCE_SHEET), srcHeaders, srcLines, srcFormats, timePeriod, countSkipped

    stage = "reading the NetSuite export"
    Application.StatusBar = MSG_TITLE & ": reading the NetSuite export..."
    Set items = ReadItemExport(itemFile, Array(NS_VENDOR_HEADER, NS_RESPONSIBLE_HEADER), SAVED_SEARCH_URL_JYSK)

    stage = "transforming the claim lines"
    Application.StatusBar = MSG_TITLE & ": transforming the claim lines..."
    TransformLines srcHeaders, srcLines, srcFormats, items, outHeaders, outLines, outFormats, vendorCol, vendorNameCol, foundAs

    ' Group the lines per vendor ID; lines without a vendor go to "No vendor"
    Set groups = CreateObject("Scripting.Dictionary")
    groups.CompareMode = vbTextCompare
    Set noVendorRows = New Collection
    For i = 1 To UBound(outLines, 1)
        Select Case foundAs(i)
            Case FOUND_I: countI = countI + 1
            Case FOUND_J: countJ = countJ + 1
            Case Else: countNone = countNone + 1
        End Select
        If CStr(outLines(i, vendorCol)) = "" Then
            noVendorRows.Add i
            If foundAs(i) <> NOT_FOUND Then countNoVendor = countNoVendor + 1
        Else
            If Not groups.Exists(outLines(i, vendorCol)) Then groups.Add outLines(i, vendorCol), New Collection
            Set groupRows = groups(outLines(i, vendorCol))
            groupRows.Add i
        End If
    Next i

    stage = "creating the sheets"
    Application.StatusBar = MSG_TITLE & ": creating the sheets..."
    DeleteEarlierOutput wb

    WriteOverviewSheet wb, outHeaders, outLines, outFormats

    vendorIds = SortedKeys(groups)
    For i = LBound(vendorIds) To UBound(vendorIds)
        Application.StatusBar = MSG_TITLE & ": vendor sheet " & (i - LBound(vendorIds) + 1) & " of " & groups.Count
        Set groupRows = groups(vendorIds(i))
        WriteGroupSheet wb, SafeSheetName(Replace(vendorIds(i), "/", "")), _
                        Trim$(outLines(groupRows(1), vendorCol) & " " & outLines(groupRows(1), vendorNameCol)), timePeriod, _
                        outHeaders, outLines, outFormats, groupRows
    Next i
    If noVendorRows.Count > 0 Then
        WriteGroupSheet wb, NO_VENDOR_SHEET, "No preferred vendor found in NetSuite", timePeriod, _
                        outHeaders, outLines, outFormats, noVendorRows
    End If

    wb.Worksheets(OVERVIEW_SHEET).Activate
    wb.Worksheets(OVERVIEW_SHEET).Range("A1").Select

    ProcessJyskClaims = "JYSK claims done: " & UBound(outLines, 1) & " claim lines." & vbCrLf & _
        countSkipped & " lines with " & SKIP_IF_ZERO_HEADER & " 0 were left out." & vbCrLf & vbCrLf & _
        "Found in the NetSuite export:" & vbCrLf & _
        "  - as I-item: " & countI & vbCrLf & _
        "  - as J-item (no I-item): " & countJ & vbCrLf & _
        "  - not found: " & countNone & vbCrLf & vbCrLf & _
        "Created sheet '" & OVERVIEW_SHEET & "' and " & groups.Count & " vendor sheets."
    If noVendorRows.Count > 0 Then
        ProcessJyskClaims = ProcessJyskClaims & vbCrLf & vbCrLf & _
            noVendorRows.Count & " lines are on sheet '" & NO_VENDOR_SHEET & "' (" & countNone & " not found, " & _
            countNoVendor & " found without a preferred vendor)."
    End If

Done:
    Application.StatusBar = False
    Application.Calculation = oldCalculation
    Application.DisplayAlerts = oldAlerts
    Application.ScreenUpdating = oldScreenUpdating
    On Error GoTo 0
    If errorText <> "" Then Err.Raise vbObjectError + 513, MSG_TITLE, errorText
    Exit Function

Failed:
    errorText = "Error while " & stage & ":" & vbCrLf & Err.Description
    Resume Done
End Function

' ===== Reading =====

' Reads the claim lines (lines with an Article) below the header row of the claims sheet. Lines
' where SKIP_IF_ZERO_HEADER is 0 or empty are left out and counted in skippedCount.
Private Sub ReadClaims(ByVal ws As Worksheet, ByRef headers() As String, ByRef lines As Variant, _
                       ByRef formats() As String, ByRef timePeriod As String, ByRef skippedCount As Long)
    Dim headerCell As Range
    Dim headerRow As Long
    Dim firstCol As Long, lastCol As Long, lastRow As Long
    Dim articleIdx As Long
    Dim skipIdx As Long
    Dim raw As Variant
    Dim r As Long, c As Long, n As Long, colCount As Long
    Dim firstLine As Long

    Set headerCell = FindCell(ws, ARTICLE_HEADER, HEADER_SEARCH_ROWS)
    If headerCell Is Nothing Then
        Err.Raise vbObjectError + 514, MSG_TITLE, "No '" & ARTICLE_HEADER & "' header found in the first " & _
                  HEADER_SEARCH_ROWS & " rows of sheet '" & ws.Name & "'."
    End If
    headerRow = headerCell.Row

    ' The header row: the filled cells left and right of "Article"
    firstCol = headerCell.Column
    Do While firstCol > 1
        If CellText(ws.Cells(headerRow, firstCol - 1).Value2) = "" Then Exit Do
        firstCol = firstCol - 1
    Loop
    lastCol = headerCell.Column
    Do While lastCol < ws.Columns.Count
        If CellText(ws.Cells(headerRow, lastCol + 1).Value2) = "" Then Exit Do
        lastCol = lastCol + 1
    Loop
    colCount = lastCol - firstCol + 1
    articleIdx = headerCell.Column - firstCol + 1

    ReDim headers(1 To colCount)
    For c = 1 To colCount
        headers(c) = CellText(ws.Cells(headerRow, firstCol + c - 1).Value2)
    Next c
    skipIdx = IndexOf(headers, SKIP_IF_ZERO_HEADER)
    If skipIdx = 0 Then
        Err.Raise vbObjectError + 515, MSG_TITLE, "Sheet '" & ws.Name & "' has no '" & SKIP_IF_ZERO_HEADER & "' column."
    End If

    ' "Time period: ..." above the header row
    timePeriod = ""
    For r = 1 To headerRow - 1
        For c = firstCol To lastCol
            If LCase$(CellText(ws.Cells(r, c).Value2)) Like "time period*" Then
                timePeriod = CellText(ws.Cells(r, c).Value2)
                Exit For
            End If
        Next c
        If timePeriod <> "" Then Exit For
    Next r

    lastRow = ws.Cells(ws.Rows.Count, headerCell.Column).End(xlUp).Row
    If lastRow <= headerRow Then Err.Raise vbObjectError + 515, MSG_TITLE, "Sheet '" & ws.Name & "' has no claim lines."

    raw = ws.Range(ws.Cells(headerRow + 1, firstCol), ws.Cells(lastRow, lastCol)).Value2
    If Not IsArray(raw) Then raw = OneCellArray(raw)

    n = 0
    skippedCount = 0
    For r = 1 To UBound(raw, 1)
        If CellText(raw(r, articleIdx)) <> "" Then
            If IsZeroOrEmpty(raw(r, skipIdx)) Then skippedCount = skippedCount + 1 Else n = n + 1
        End If
    Next r
    If n = 0 And skippedCount > 0 Then
        Err.Raise vbObjectError + 515, MSG_TITLE, "All " & skippedCount & " claim lines on sheet '" & ws.Name & "' have " & _
                  SKIP_IF_ZERO_HEADER & " 0, so there is nothing to claim."
    End If
    If n = 0 Then Err.Raise vbObjectError + 515, MSG_TITLE, "Sheet '" & ws.Name & "' has no claim lines."

    ReDim lines(1 To n, 1 To colCount)
    n = 0
    For r = 1 To UBound(raw, 1)
        If CellText(raw(r, articleIdx)) <> "" And Not IsZeroOrEmpty(raw(r, skipIdx)) Then
            n = n + 1
            If firstLine = 0 Then firstLine = headerRow + r
            For c = 1 To colCount
                lines(n, c) = raw(r, c)
            Next c
        End If
    Next r

    ' Text columns stay text (keeps leading zeros, e.g. PG "045"), other columns get the format
    ' of the first claim line
    formats = ColumnFormats(ws, firstLine, firstCol, lines)
End Sub

' ===== Transforming =====

Private Sub TransformLines(ByRef srcHeaders() As String, ByRef srcLines As Variant, ByRef srcFormats() As String, _
                           ByVal items As Object, ByRef outHeaders() As String, ByRef outLines As Variant, _
                           ByRef outFormats() As String, ByRef vendorCol As Long, ByRef vendorNameCol As Long, _
                           ByRef foundAs() As Long)
    Dim srcCount As Long, outCount As Long, lineCount As Long
    Dim articleIdx As Long, manufacturerIdx As Long
    Dim sourceOf() As Long          ' source column of each output column (0 = new column)
    Dim itemCol As Long, descriptionCol As Long, responsibleCol As Long
    Dim c As Long, k As Long, r As Long
    Dim itemNumber As String, itemDescription As String
    Dim info As Variant

    srcCount = UBound(srcHeaders)
    lineCount = UBound(srcLines, 1)
    articleIdx = IndexOf(srcHeaders, ARTICLE_HEADER)
    manufacturerIdx = IndexOf(srcHeaders, MANUFACTURER_HEADER)

    ' Article becomes Item Number + Description, and the three NetSuite columns are added
    outCount = srcCount + 4
    ReDim outHeaders(1 To outCount)
    ReDim outFormats(1 To outCount)
    ReDim sourceOf(1 To outCount)

    k = 0
    For c = 1 To srcCount
        ' Without a Manufacturer column, the NetSuite columns go in front of Item Number
        If c = articleIdx And manufacturerIdx = 0 Then
            AddColumn outHeaders, outFormats, k, VENDOR_ID_HEADER: vendorCol = k
            AddColumn outHeaders, outFormats, k, VENDOR_NAME_HEADER: vendorNameCol = k
            AddColumn outHeaders, outFormats, k, RESPONSIBLE_HEADER: responsibleCol = k
        End If
        If c = articleIdx Then
            AddColumn outHeaders, outFormats, k, ITEM_NUMBER_HEADER: itemCol = k
            AddColumn outHeaders, outFormats, k, DESCRIPTION_HEADER: descriptionCol = k
        Else
            k = k + 1
            outHeaders(k) = srcHeaders(c)
            outFormats(k) = srcFormats(c)
            sourceOf(k) = c
        End If
        If c = manufacturerIdx Then
            AddColumn outHeaders, outFormats, k, VENDOR_ID_HEADER: vendorCol = k
            AddColumn outHeaders, outFormats, k, VENDOR_NAME_HEADER: vendorNameCol = k
            AddColumn outHeaders, outFormats, k, RESPONSIBLE_HEADER: responsibleCol = k
        End If
    Next c

    ReDim outLines(1 To lineCount, 1 To outCount)
    ReDim foundAs(1 To lineCount)
    For r = 1 To lineCount
        For k = 1 To outCount
            If sourceOf(k) > 0 Then outLines(r, k) = srcLines(r, sourceOf(k))
        Next k

        SplitArticle CellText(srcLines(r, articleIdx)), itemNumber, itemDescription
        outLines(r, descriptionCol) = itemDescription
        If items.Exists("I" & itemNumber) Then
            foundAs(r) = FOUND_I
            outLines(r, itemCol) = "I" & itemNumber
        ElseIf items.Exists("J" & itemNumber) Then
            foundAs(r) = FOUND_J
            outLines(r, itemCol) = "J" & itemNumber
        Else
            foundAs(r) = NOT_FOUND
            outLines(r, itemCol) = "I" & itemNumber
        End If

        If foundAs(r) = NOT_FOUND Then
            outLines(r, vendorCol) = ""
            outLines(r, vendorNameCol) = ""
            outLines(r, responsibleCol) = ""
        Else
            info = items(outLines(r, itemCol))
            outLines(r, vendorCol) = VendorId(info(0))
            outLines(r, vendorNameCol) = VendorName(info(0))
            outLines(r, responsibleCol) = info(1)
        End If
    Next r
End Sub

Private Sub AddColumn(ByRef headers() As String, ByRef formats() As String, ByRef k As Long, ByVal header As String)
    k = k + 1
    headers(k) = header
    formats(k) = "@"
End Sub

' "3600604 Hallway unit TERPET" -> "3600604" and "Hallway unit TERPET" (split at the first space)
Private Sub SplitArticle(ByVal article As String, ByRef itemNumber As String, ByRef itemDescription As String)
    Dim p As Long
    p = InStr(article, " ")
    If p = 0 Then
        itemNumber = Trim$(article)
        itemDescription = ""
    Else
        itemNumber = Trim$(Left$(article, p - 1))
        itemDescription = Trim$(Mid$(article, p + 1))
    End If
End Sub

' ===== Writing =====

Private Sub WriteOverviewSheet(ByVal wb As Workbook, ByRef headers() As String, ByRef lines As Variant, _
                               ByRef formats() As String)
    Dim ws As Worksheet
    Dim lo As ListObject

    Set ws = AddSheet(wb, OVERVIEW_SHEET)
    Set lo = WriteTable(ws, 1, headers, lines, formats, OVERVIEW_TABLE)
    FitColumns lo.Range
End Sub

' A vendor sheet (or the "No vendor" sheet): heading, totals, and the given lines as a table.
Private Sub WriteGroupSheet(ByVal wb As Workbook, ByVal sheetName As String, ByVal heading As String, _
                            ByVal timePeriod As String, ByRef headers() As String, ByRef lines As Variant, _
                            ByRef formats() As String, ByVal rowNumbers As Collection)
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim groupLines As Variant
    Dim tableName As String
    Dim r As Long, c As Long, n As Long
    Dim summaryCol As Long

    ReDim groupLines(1 To rowNumbers.Count, 1 To UBound(headers))
    For r = 1 To rowNumbers.Count
        For c = 1 To UBound(headers)
            groupLines(r, c) = lines(rowNumbers(r), c)
        Next c
    Next r

    If sheetName = NO_VENDOR_SHEET Then tableName = NO_VENDOR_TABLE Else tableName = "tbl" & TableSafeName(sheetName)

    Set ws = AddSheet(wb, sheetName)
    Set lo = WriteTable(ws, TABLE_HEADER_ROW, headers, groupLines, formats, tableName)

    With ws.Range("A1")
        .NumberFormat = "@"
        .Value = heading
        .Font.Bold = True
        .Font.Size = 14
    End With
    With ws.Range("A2")
        .NumberFormat = "@"
        If timePeriod = "" Then .Value = "JYSK Claims Settlement Report" Else .Value = "JYSK Claims Settlement Report - " & timePeriod
    End With

    ' Totals: one label + value pair per column (labels in row 4, values in row 5)
    summaryCol = 0
    AddSummary ws, summaryCol, "Claim lines", "=ROWS(" & tableName & ")", "#,##0"
    AddSumOfColumn ws, summaryCol, lo, headers, formats, "Total Claims Units", "Total Claims Units"
    AddSumOfColumn ws, summaryCol, lo, headers, formats, "Total Claims + BOM Used as Spareparts Value", "Claims + BOM Value (DKK)"
    AddSumOfColumn ws, summaryCol, lo, headers, formats, "Cost Covered by JYSK", "Cost Covered by JYSK (DKK)"
    AddSumOfColumn ws, summaryCol, lo, headers, formats, "Cost Covered by Supplier", "Cost Covered by Supplier (DKK)"
    With ws.Range(ws.Cells(SUMMARY_LABEL_ROW, 1), ws.Cells(SUMMARY_LABEL_ROW, summaryCol))
        .Font.Bold = True
        .WrapText = True
        .VerticalAlignment = xlTop
        .Interior.Color = RGB(221, 235, 247)
    End With
    With ws.Range(ws.Cells(SUMMARY_LABEL_ROW + 1, 1), ws.Cells(SUMMARY_LABEL_ROW + 1, summaryCol))
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
    End With

    FitColumns lo.Range, summaryCol, MIN_SUMMARY_WIDTH
    ws.Rows(SUMMARY_LABEL_ROW).AutoFit
End Sub

Private Sub AddSumOfColumn(ByVal ws As Worksheet, ByRef summaryCol As Long, ByVal lo As ListObject, _
                           ByRef headers() As String, ByRef formats() As String, ByVal header As String, ByVal labelText As String)
    Dim idx As Long
    idx = IndexOf(headers, header)
    If idx = 0 Then Exit Sub ' column not in this report
    AddSummary ws, summaryCol, labelText, "=SUM(" & lo.Name & "[" & EscapeColumnName(headers(idx)) & "])", formats(idx)
End Sub

Private Sub AddSummary(ByVal ws As Worksheet, ByRef summaryCol As Long, ByVal labelText As String, _
                       ByVal cellFormula As String, ByVal cellFormat As String)
    summaryCol = summaryCol + 1
    ws.Cells(SUMMARY_LABEL_ROW, summaryCol).Value = labelText
    ws.Cells(SUMMARY_LABEL_ROW + 1, summaryCol).NumberFormat = cellFormat
    ws.Cells(SUMMARY_LABEL_ROW + 1, summaryCol).Formula = cellFormula
End Sub

' ===== Sheets =====

' Sheets made by an earlier run: the overview, "No vendor", and VEN + digits
Private Function IsOutputSheet(ByVal sheetName As String) As Boolean
    IsOutputSheet = StrComp(sheetName, OVERVIEW_SHEET, vbTextCompare) = 0 _
                 Or StrComp(sheetName, NO_VENDOR_SHEET, vbTextCompare) = 0 _
                 Or (UCase$(sheetName) Like "VEN#*" And Not Mid$(sheetName, 4) Like "*[!0-9]*")
End Function

Private Function HasEarlierOutput(ByVal wb As Workbook) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If IsOutputSheet(ws.Name) Then
            HasEarlierOutput = True
            Exit Function
        End If
    Next ws
End Function

Private Sub DeleteEarlierOutput(ByVal wb As Workbook)
    Dim i As Long
    For i = wb.Worksheets.Count To 1 Step -1
        If IsOutputSheet(wb.Worksheets(i).Name) Then wb.Worksheets(i).Delete
    Next i
End Sub

' ===== Helpers =====

' Structured references need ' in front of [ ] # and '
Private Function EscapeColumnName(ByVal columnName As String) As String
    columnName = Replace(columnName, "'", "''")
    columnName = Replace(columnName, "[", "'[")
    columnName = Replace(columnName, "]", "']")
    columnName = Replace(columnName, "#", "'#")
    EscapeColumnName = columnName
End Function

Private Function SortedKeys(ByVal dict As Object) As Variant
    Dim keys As Variant
    Dim i As Long, j As Long
    Dim tmp As Variant
    keys = dict.keys
    For i = LBound(keys) + 1 To UBound(keys)
        tmp = keys(i)
        j = i - 1
        Do While j >= LBound(keys)
            If StrComp(keys(j), tmp, vbTextCompare) <= 0 Then Exit Do
            keys(j + 1) = keys(j)
            j = j - 1
        Loop
        keys(j + 1) = tmp
    Next i
    SortedKeys = keys
End Function
