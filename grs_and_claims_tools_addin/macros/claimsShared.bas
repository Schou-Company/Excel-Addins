Attribute VB_Name = "claimsShared"
Option Explicit
Option Private Module
'
' Helpers shared by the claims buttons (modules jyskClaims and actionClaims):
' - the NetSuite item master list: sending the user to the saved search, picking and reading the export
' - reading claim sheets, writing tables, sheets and column widths
' - small text helpers (cell text, vendor ID / name)
'
' "Option Private Module": the public procedures can be used by the other modules of this add-in,
' but don't show up as worksheet functions or macros in Excel.

' NetSuite saved searches with the item data, one per customer, so each can have its own fields.
' JYSK: "POWERBI MANUAL Item master list"
Public Const SAVED_SEARCH_URL_JYSK As String = "https://7046381.app.netsuite.com/app/common/search/searchresults.nl?searchid=4136&whence="
' Action: has fields only the Action claims use
Public Const SAVED_SEARCH_URL_ACTION As String = "https://7046381.app.netsuite.com/app/common/search/searchresults.nl?searchid=14271&whence="
Public Const NS_ITEM_HEADER As String = "sku_reference_schou"

Private Const HEADER_SEARCH_COLUMNS As Long = 100
Private Const MAX_COLUMN_WIDTH As Double = 60
Private Const TABLE_STYLE As String = "TableStyleMedium2"

' ===== NetSuite item master list =====

' Tells the user they will be taken to the saved search at searchUrl, opens it, and lets them pick
' the exported file. Returns the file path, or "" when the user cancels.
Public Function AskForItemExport(ByVal msgTitle As String, ByVal searchUrl As String) As String
    If MsgBox("You will now be taken to the NetSuite saved search with the item data (saved search " & _
              SearchId(searchUrl) & ")." & vbCrLf & vbCrLf & _
              "Export it to Excel there, and save the file." & vbCrLf & _
              "In the next step, browse to the exported file.", vbOKCancel + vbInformation, msgTitle) = vbCancel Then Exit Function

    On Error Resume Next
    ThisWorkbook.FollowHyperlink Address:=searchUrl, NewWindow:=True
    If Err.Number <> 0 Then
        On Error GoTo 0
        MsgBox "The saved search could not be opened. Open this link in your browser:" & vbCrLf & vbCrLf & _
               searchUrl, vbExclamation, msgTitle
    End If
    On Error GoTo 0

    AskForItemExport = PickItemFile()
End Function

' "...searchresults.nl?searchid=14271&whence=" -> "14271"
Private Function SearchId(ByVal searchUrl As String) As String
    Dim p As Long
    p = InStr(1, searchUrl, "searchid=", vbTextCompare)
    If p = 0 Then Exit Function
    SearchId = Split(Mid$(searchUrl, p + Len("searchid=")), "&")(0)
End Function

Private Function PickItemFile() As String
    Dim downloads As String
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Select the exported NetSuite item master list"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel and CSV files", "*.xls; *.xlsx; *.xlsm; *.csv"
        downloads = Environ$("USERPROFILE") & "\Downloads\"
        If Dir(downloads, vbDirectory) <> "" Then .InitialFileName = downloads
        If .Show = -1 Then PickItemFile = .SelectedItems(1)
    End With
End Function

' Reads the NetSuite export of the saved search at searchUrl (only used in error messages).
' Key: sku_reference_schou (not case-sensitive), value: an array with the values of valueHeaders
' (texts trimmed, numbers as numbers, empty cells as "").
' An item can be listed more than once; the first line with a value in the first of valueHeaders wins.
Public Function ReadItemExport(ByVal path As String, ByVal valueHeaders As Variant, ByVal searchUrl As String) As Object
    Dim itemWb As Workbook
    Dim wasOpen As Boolean
    Dim ws As Worksheet
    Dim headerCell As Range
    Dim firstRow As Long, lastRow As Long
    Dim skus As Variant
    Dim valueCols() As Variant
    Dim missing As String
    Dim items As Object
    Dim key As String
    Dim values() As Variant
    Dim known As Variant
    Dim h As Long, r As Long, n As Long
    Dim errorText As String

    On Error GoTo Failed
    Set itemWb = OpenWorkbook(path, wasOpen)
    Set ws = itemWb.Worksheets(1)

    Set headerCell = FindCell(ws, NS_ITEM_HEADER, 5)
    If headerCell Is Nothing Then
        errorText = "The file '" & itemWb.Name & "' has no '" & NS_ITEM_HEADER & "' column." & vbCrLf & _
                    "Make sure you picked the export of NetSuite saved search " & SearchId(searchUrl) & "."
        GoTo Done
    End If

    n = UBound(valueHeaders) - LBound(valueHeaders) + 1
    ReDim valueCols(1 To n)
    For h = 1 To n
        valueCols(h) = HeaderColumn(ws, headerCell.Row, valueHeaders(LBound(valueHeaders) + h - 1))
        If valueCols(h) = 0 Then missing = missing & IIf(missing = "", "", ", ") & "'" & valueHeaders(LBound(valueHeaders) + h - 1) & "'"
    Next h
    If missing <> "" Then
        errorText = "The file '" & itemWb.Name & "' has no column " & missing & "." & vbCrLf & _
                    "Make sure you picked the export of NetSuite saved search " & SearchId(searchUrl) & "."
        GoTo Done
    End If

    firstRow = headerCell.Row + 1
    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastRow < firstRow Then
        errorText = "The file '" & itemWb.Name & "' has no items."
        GoTo Done
    End If
    skus = ColumnValues(ws, headerCell.Column, firstRow, lastRow)
    For h = 1 To n
        valueCols(h) = ColumnValues(ws, CLng(valueCols(h)), firstRow, lastRow)
    Next h

    Set items = CreateObject("Scripting.Dictionary")
    items.CompareMode = vbTextCompare
    ReDim values(0 To n - 1)
    For r = 1 To UBound(skus, 1)
        key = CellText(skus(r, 1))
        If key <> "" Then
            For h = 1 To n
                values(h - 1) = ExportValue(valueCols(h)(r, 1))
            Next h
            If Not items.Exists(key) Then
                items.Add key, values
            ElseIf CStr(values(0)) <> "" Then
                known = items(key)
                If CStr(known(0)) = "" Then items(key) = values
            End If
        End If
    Next r
    Set ReadItemExport = items

Done:
    On Error GoTo 0
    If Not itemWb Is Nothing And Not wasOpen Then itemWb.Close SaveChanges:=False
    If errorText <> "" Then Err.Raise vbObjectError + 516, "claimsShared", errorText
    Exit Function

Failed:
    errorText = Err.Description
    Resume Done
End Function

' Texts trimmed, numbers as they are, empty cells and errors as ""
Private Function ExportValue(ByVal v As Variant) As Variant
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        ExportValue = ""
    ElseIf VarType(v) = vbString Then
        ExportValue = CellText(v)
    Else
        ExportValue = v
    End If
End Function

' The workbook at path; when it is already open it is used as it is (wasOpen = True).
Public Function OpenWorkbook(ByVal path As String, ByRef wasOpen As Boolean) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Then
            wasOpen = True
            Set OpenWorkbook = wb
            Exit Function
        End If
    Next wb
    wasOpen = False
    Set OpenWorkbook = Workbooks.Open(fileName:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
End Function

' ===== Reading claim sheets =====

' Number format per column: text columns stay text (keeps leading zeros, e.g. "045"), other
' columns get the format of the first line (sheet row firstLineRow, columns from firstCol).
Public Function ColumnFormats(ByVal ws As Worksheet, ByVal firstLineRow As Long, ByVal firstCol As Long, _
                              ByRef lines As Variant) As String()
    Dim formats() As String
    Dim r As Long, c As Long
    ReDim formats(1 To UBound(lines, 2))
    For c = 1 To UBound(lines, 2)
        formats(c) = ws.Cells(firstLineRow, firstCol + c - 1).NumberFormat
        For r = 1 To UBound(lines, 1)
            If VarType(lines(r, c)) = vbString Then
                formats(c) = "@"
                Exit For
            End If
        Next r
    Next c
    ColumnFormats = formats
End Function

' ===== Writing =====

' Writes headers and lines as a table with its top-left corner in column A of row topRow.
Public Function WriteTable(ByVal ws As Worksheet, ByVal topRow As Long, ByRef headers() As String, _
                           ByRef lines As Variant, ByRef formats() As String, ByVal tableName As String) As ListObject
    Dim colCount As Long, lineCount As Long
    Dim c As Long
    Dim headerValues As Variant
    Dim lo As ListObject

    colCount = UBound(headers)
    lineCount = UBound(lines, 1)

    ReDim headerValues(1 To 1, 1 To colCount)
    For c = 1 To colCount
        headerValues(1, c) = headers(c)
    Next c
    ws.Cells(topRow, 1).Resize(1, colCount).NumberFormat = "@"
    ws.Cells(topRow, 1).Resize(1, colCount).Value = headerValues

    ' Formats first, so text such as "045" stays text
    For c = 1 To colCount
        ws.Cells(topRow + 1, c).Resize(lineCount, 1).NumberFormat = formats(c)
    Next c
    ws.Cells(topRow + 1, 1).Resize(lineCount, colCount).Value2 = lines

    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Cells(topRow, 1).Resize(lineCount + 1, colCount), , xlYes)
    lo.Name = tableName
    lo.TableStyle = TABLE_STYLE
    Set WriteTable = lo
End Function

' Fits the columns to the table data; the header row wraps, so long headers don't make wide
' columns. Each column is at least as wide as the longest word of its header, at most
' MAX_COLUMN_WIDTH, and the first minWidthColumns columns are at least minWidth wide.
Public Sub FitColumns(ByVal tableRange As Range, Optional ByVal minWidthColumns As Long = 0, _
                      Optional ByVal minWidth As Double = 0)
    Dim col As Range
    Dim headerRow As Range
    Dim colMinWidth As Double

    Set headerRow = tableRange.Rows(1)
    tableRange.Offset(1, 0).Resize(tableRange.Rows.Count - 1).Columns.AutoFit
    For Each col In tableRange.Columns
        colMinWidth = LongestWord(CStr(col.Cells(1, 1).Value)) + 3
        If col.Column <= minWidthColumns And colMinWidth < minWidth Then colMinWidth = minWidth
        If col.ColumnWidth < colMinWidth Then col.ColumnWidth = colMinWidth
        If col.ColumnWidth > MAX_COLUMN_WIDTH Then col.ColumnWidth = MAX_COLUMN_WIDTH
    Next col
    headerRow.WrapText = True
    headerRow.VerticalAlignment = xlTop
    headerRow.EntireRow.AutoFit
End Sub

Private Function LongestWord(ByVal headerText As String) As Long
    Dim word As Variant
    For Each word In Split(headerText, " ")
        If Len(word) > LongestWord Then LongestWord = Len(word)
    Next word
End Function

' ===== Sheets =====

' Adds a sheet named sheetName (an existing sheet with that name is deleted first), after
' afterSheet, or at the end when afterSheet is not given.
Public Function AddSheet(ByVal wb As Workbook, ByVal sheetName As String, Optional ByVal afterSheet As Object) As Worksheet
    Dim ws As Worksheet
    If SheetExists(wb, sheetName) Then wb.Worksheets(sheetName).Delete
    If afterSheet Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    Else
        Set ws = wb.Worksheets.Add(After:=afterSheet)
    End If
    ws.Name = sheetName
    Set AddSheet = ws
End Function

Public Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next ws
End Function

Public Function SafeSheetName(ByVal sheetName As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "?", "*", "[", "]")
        sheetName = Replace(sheetName, ch, "")
    Next ch
    SafeSheetName = Left$(sheetName, 31)
End Function

Public Function TableSafeName(ByVal sheetName As String) As String
    Dim i As Long
    Dim ch As String
    For i = 1 To Len(sheetName)
        ch = Mid$(sheetName, i, 1)
        If ch Like "[A-Za-z0-9_]" Then TableSafeName = TableSafeName & ch Else TableSafeName = TableSafeName & "_"
    Next i
End Function

' ===== Helpers =====

' True for a line with nothing to claim: an empty cell, empty text, or 0 (also "0" as text).
' Errors such as #N/A are not 0.
Public Function IsZeroOrEmpty(ByVal v As Variant) As Boolean
    Dim cellValue As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then
        IsZeroOrEmpty = True
    ElseIf VarType(v) = vbString Then
        cellValue = CellText(v)
        If cellValue = "" Then
            IsZeroOrEmpty = True
        ElseIf IsNumeric(cellValue) Then
            IsZeroOrEmpty = (CDbl(cellValue) = 0)
        End If
    ElseIf IsNumeric(v) Then
        IsZeroOrEmpty = (v = 0)
    End If
End Function

' Text of a cell value: errors and empty cells give "", non-breaking spaces count as spaces.
Public Function CellText(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    CellText = Trim$(Replace(CStr(v), Chr$(160), " "))
End Function

' First cell in the top rows of the sheet whose text equals the header (not case-sensitive).
Public Function FindCell(ByVal ws As Worksheet, ByVal header As String, ByVal rowCount As Long) As Range
    Dim values As Variant
    Dim r As Long, c As Long
    values = ws.Range("A1").Resize(rowCount, HEADER_SEARCH_COLUMNS).Value2
    For r = 1 To rowCount
        For c = 1 To HEADER_SEARCH_COLUMNS
            If StrComp(CellText(values(r, c)), header, vbTextCompare) = 0 Then
                Set FindCell = ws.Cells(r, c)
                Exit Function
            End If
        Next c
    Next r
End Function

Public Function HeaderColumn(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal header As String) As Long
    Dim values As Variant
    Dim c As Long
    values = ws.Cells(headerRow, 1).Resize(1, HEADER_SEARCH_COLUMNS).Value2
    For c = 1 To HEADER_SEARCH_COLUMNS
        If StrComp(CellText(values(1, c)), header, vbTextCompare) = 0 Then
            HeaderColumn = c
            Exit Function
        End If
    Next c
End Function

Public Function IndexOf(ByRef headers() As String, ByVal header As String) As Long
    Dim c As Long
    For c = LBound(headers) To UBound(headers)
        If StrComp(Trim$(headers(c)), header, vbTextCompare) = 0 Then
            IndexOf = c
            Exit Function
        End If
    Next c
End Function

' Values of one column as a 2D array (1 To n, 1 To 1), also when it is a single cell.
Public Function ColumnValues(ByVal ws As Worksheet, ByVal col As Long, ByVal firstRow As Long, ByVal lastRow As Long) As Variant
    Dim v As Variant
    v = ws.Range(ws.Cells(firstRow, col), ws.Cells(lastRow, col)).Value2
    If Not IsArray(v) Then v = OneCellArray(v)
    ColumnValues = v
End Function

Public Function OneCellArray(ByVal v As Variant) As Variant
    Dim a As Variant
    ReDim a(1 To 1, 1 To 1)
    a(1, 1) = v
    OneCellArray = a
End Function

' "VEN/105552 Fuzhou Biquan Trading Co., Ltd" -> "VEN/105552"
Public Function VendorId(ByVal vendor As String) As String
    Dim p As Long
    vendor = Trim$(vendor)
    p = InStr(vendor, " ")
    If p = 0 Then VendorId = vendor Else VendorId = Left$(vendor, p - 1)
End Function

' "VEN/105552 Fuzhou Biquan Trading Co., Ltd" -> "Fuzhou Biquan Trading Co., Ltd"
Public Function VendorName(ByVal vendor As String) As String
    Dim p As Long
    vendor = Trim$(vendor)
    p = InStr(vendor, " ")
    If p > 0 Then VendorName = Trim$(Mid$(vendor, p + 1))
End Function
