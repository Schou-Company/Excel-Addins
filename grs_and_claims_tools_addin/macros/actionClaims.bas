Attribute VB_Name = "actionClaims"
Option Explicit
'
' "Claims: Action" button (ThisWorkbook.formatClaimsAction).
'
' Input: the active workbook is an Action claim report. The user picks one of its sheets (Q1, Q2,
' "Total for aaret", ...): a sheet with a "Schou Item no." header and claim lines below it.
' Lines where "Final invoice sum" is 0 or empty are left out (see SKIP_IF_ZERO_HEADER).
'
' 1. The user is sent to the NetSuite saved search 14271 (SAVED_SEARCH_URL_ACTION), exports it and picks
'    the exported file (see claimsShared). Used from it: sku_reference_schou, Preferred Vendor
'    (Schou DK) and the sales price (NS_SALES_PRICE_HEADER).
' 2. Sheet "<sheet> transformed", right after the picked sheet: all columns and lines of the picked
'    sheet as a table, with four columns added after "Schou Item no.":
'      NetSuite Preferred Vendor ID   VEN/123456 (the preferred vendor split at the first space)
'      NetSuite Preferred Vendor Name
'      Sales Price                    NS_SALES_PRICE_HEADER from NetSuite (DKK)
'      Claim Quantity                 see the settings below
'    The item is looked up with Schou Item no. as it is (e.g. 100124).
'    Lines without a claim quantity (item not found, no sales price, no Final invoice sum) are
'    highlighted.
'
' Running it again for the same sheet replaces the transformed sheet. Nothing is saved.

' ===== Settings: claim quantity ============================================================
'
' Claim Quantity = ROUNDUP( <CLAIM_BASIS_HEADER> * EUR_TO_DKK / (<NS_SALES_PRICE_HEADER> * SALES_PRICE_FACTOR), 0 )
'
' CLAIM_BASIS_HEADER: header text of the claim sheet column used as the basis (column O in the
'                     sample). The column is found by this text; upper/lower case and spaces
'                     before/after it don't matter.
' SALES_PRICE_FACTOR: factor on the sales price.
' EUR_TO_DKK:         the claim sheet amounts are in EUR, the sales price is in DKK.
' SKIP_IF_ZERO_HEADER: lines where this column is 0 or empty are left out of the transformed sheet.
Private Const CLAIM_BASIS_HEADER As String = "Final invoice sum"
Private Const SALES_PRICE_FACTOR As Double = 0.85
Private Const EUR_TO_DKK As Double = 7.46
Private Const SKIP_IF_ZERO_HEADER As String = "Final invoice sum"
' ===========================================================================================

Private Const MSG_TITLE As String = "Claims: Action"
Private Const ITEM_HEADER As String = "Schou Item no."
Private Const OUTPUT_SUFFIX As String = " transformed"

' Columns of the NetSuite export (sku_reference_schou is the key, see claimsShared)
Private Const NS_VENDOR_HEADER As String = "Preferred Vendor"
Private Const NS_SALES_PRICE_HEADER As String = "sales_gross_price"

' New columns
Private Const VENDOR_ID_HEADER As String = "NetSuite Preferred Vendor ID"
Private Const VENDOR_NAME_HEADER As String = "NetSuite Preferred Vendor Name"
Private Const SALES_PRICE_HEADER As String = "Sales Price"
Private Const CLAIM_QUANTITY_HEADER As String = "Claim Quantity"
Private Const SALES_PRICE_FORMAT As String = "#,##0.00"
Private Const CLAIM_QUANTITY_FORMAT As String = "#,##0"

Private Const HEADER_SEARCH_ROWS As Long = 20
Private Const NO_QUANTITY_COLOR As Long = 14083324    ' light orange, RGB(252, 228, 214)

Public Sub RunActionClaims()
    Dim wb As Workbook
    Dim sheetNames As Collection
    Dim sheetName As String
    Dim itemFile As String
    Dim summary As String

    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        MsgBox "Open the Action claim report first.", vbExclamation, MSG_TITLE
        Exit Sub
    End If

    Set sheetNames = ClaimSheets(wb)
    If sheetNames.Count = 0 Then
        MsgBox "The active workbook has no sheet with a '" & ITEM_HEADER & "' column and claim lines." & vbCrLf & vbCrLf & _
               "Open the Action claim report and try again.", vbExclamation, MSG_TITLE
        Exit Sub
    End If

    sheetName = PickSheet(wb, sheetNames)
    If sheetName = "" Then Exit Sub

    If SheetExists(wb, OutputSheetName(sheetName)) Then
        If MsgBox("Sheet '" & OutputSheetName(sheetName) & "' already exists." & vbCrLf & vbCrLf & _
                  "It will be deleted and created again. Continue?", vbYesNo + vbQuestion, MSG_TITLE) = vbNo Then Exit Sub
    End If

    itemFile = AskForItemExport(MSG_TITLE, SAVED_SEARCH_URL_ACTION)
    If itemFile = "" Then Exit Sub

    On Error GoTo Failed
    summary = ProcessActionClaims(wb.Name, sheetName, itemFile)
    MsgBox summary, vbInformation, MSG_TITLE
    Exit Sub

Failed:
    MsgBox "The Action claims could not be processed." & vbCrLf & vbCrLf & Err.Description, vbExclamation, MSG_TITLE
End Sub

' Does the whole transformation of one sheet without asking anything (also used for testing).
' Returns the text for the message at the end.
Public Function ProcessActionClaims(ByVal claimsWorkbookName As String, ByVal sheetName As String, _
                                    ByVal itemFile As String) As String
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim oldScreenUpdating As Boolean
    Dim oldAlerts As Boolean
    Dim oldCalculation As XlCalculation
    Dim stage As String
    Dim errorText As String

    Dim srcHeaders() As String
    Dim srcLines As Variant
    Dim srcFormats() As String
    Dim items As Object
    Dim outHeaders() As String
    Dim outLines As Variant
    Dim outFormats() As String
    Dim noQuantityRows As Collection
    Dim countNotFound As Long, countNoPrice As Long, countNoBasis As Long
    Dim countSkipped As Long

    Dim wsOut As Worksheet
    Dim lo As ListObject
    Dim i As Long

    Set wb = Workbooks(claimsWorkbookName)
    Set ws = wb.Worksheets(sheetName)
    oldScreenUpdating = Application.ScreenUpdating
    oldAlerts = Application.DisplayAlerts
    oldCalculation = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    On Error GoTo Failed

    stage = "reading sheet '" & sheetName & "'"
    Application.StatusBar = MSG_TITLE & ": reading the claims..."
    ReadClaimSheet ws, srcHeaders, srcLines, srcFormats, countSkipped

    stage = "reading the NetSuite export"
    Application.StatusBar = MSG_TITLE & ": reading the NetSuite export..."
    Set items = ReadItemExport(itemFile, Array(NS_VENDOR_HEADER, NS_SALES_PRICE_HEADER), SAVED_SEARCH_URL_ACTION)

    stage = "transforming the claim lines"
    Application.StatusBar = MSG_TITLE & ": transforming the claim lines..."
    TransformLines srcHeaders, srcLines, srcFormats, items, outHeaders, outLines, outFormats, _
                   noQuantityRows, countNotFound, countNoPrice, countNoBasis

    stage = "creating the sheet"
    Application.StatusBar = MSG_TITLE & ": creating the sheet..."
    Set wsOut = AddSheet(wb, OutputSheetName(sheetName), ws)
    Set lo = WriteTable(wsOut, 1, outHeaders, outLines, outFormats, "tblAction" & TableSafeName(sheetName))
    For i = 1 To noQuantityRows.Count
        lo.DataBodyRange.Rows(noQuantityRows(i)).Interior.Color = NO_QUANTITY_COLOR
    Next i
    FitColumns lo.Range

    wsOut.Activate
    wsOut.Range("A1").Select

    ProcessActionClaims = "Action claims done: sheet '" & sheetName & "', " & UBound(outLines, 1) & " claim lines." & vbCrLf & _
        countSkipped & " lines with " & SKIP_IF_ZERO_HEADER & " 0 were left out." & vbCrLf & vbCrLf & _
        "Claim quantity calculated: " & (UBound(outLines, 1) - noQuantityRows.Count) & " lines" & vbCrLf & _
        "No claim quantity (highlighted): " & noQuantityRows.Count & " lines" & vbCrLf & _
        "  - item not found in the NetSuite export: " & countNotFound & vbCrLf & _
        "  - no " & NS_SALES_PRICE_HEADER & " in NetSuite: " & countNoPrice & vbCrLf & _
        "  - no " & CLAIM_BASIS_HEADER & ": " & countNoBasis & vbCrLf & vbCrLf & _
        "Claim Quantity = " & CLAIM_BASIS_HEADER & " x " & EUR_TO_DKK & " / (" & NS_SALES_PRICE_HEADER & " x " & SALES_PRICE_FACTOR & "), rounded up." & vbCrLf & vbCrLf & _
        "Created sheet '" & wsOut.Name & "'."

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

' ===== Picking the sheet =====

' Visible sheets with a "Schou Item no." header and at least one line below it
' (sheets made by this button are left out).
Private Function ClaimSheets(ByVal wb As Workbook) As Collection
    Dim ws As Worksheet
    Dim headerCell As Range
    Set ClaimSheets = New Collection
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible And Not IsOutputSheet(ws.Name) Then
            Set headerCell = FindCell(ws, ITEM_HEADER, HEADER_SEARCH_ROWS)
            If Not headerCell Is Nothing Then
                If LastDataRow(ws) > headerCell.Row Then ClaimSheets.Add ws.Name
            End If
        End If
    Next ws
End Function

' Asks for the number of the sheet to transform. Returns the sheet name, or "" when cancelled.
Private Function PickSheet(ByVal wb As Workbook, ByVal sheetNames As Collection) As String
    Dim prompt As String
    Dim defaultChoice As Long
    Dim answer As Variant
    Dim i As Long

    defaultChoice = 1
    For i = 1 To sheetNames.Count
        prompt = prompt & vbCrLf & i & " = " & sheetNames(i)
        If sheetNames(i) = wb.ActiveSheet.Name Then defaultChoice = i
    Next i
    prompt = "Which sheet should be transformed? Type its number:" & vbCrLf & prompt

    Do
        answer = Application.InputBox(prompt, MSG_TITLE, defaultChoice, Type:=1)
        If VarType(answer) = vbBoolean Then Exit Function ' Cancel
        If answer >= 1 And answer <= sheetNames.Count And answer = Int(answer) Then
            PickSheet = sheetNames(CLng(answer))
            Exit Function
        End If
        MsgBox "Type a number from 1 to " & sheetNames.Count & ".", vbExclamation, MSG_TITLE
    Loop
End Function

Private Function OutputSheetName(ByVal sheetName As String) As String
    OutputSheetName = Left$(sheetName, 31 - Len(OUTPUT_SUFFIX)) & OUTPUT_SUFFIX
End Function

Private Function IsOutputSheet(ByVal sheetName As String) As Boolean
    IsOutputSheet = LCase$(Right$(sheetName, Len(OUTPUT_SUFFIX))) = LCase$(OUTPUT_SUFFIX)
End Function

' ===== Reading =====

' Reads all columns (first to last header) and all non-empty lines below the "Schou Item no." header
' row. Lines where SKIP_IF_ZERO_HEADER is 0 or empty are left out and counted in skippedCount.
Private Sub ReadClaimSheet(ByVal ws As Worksheet, ByRef headers() As String, ByRef lines As Variant, _
                           ByRef formats() As String, ByRef skippedCount As Long)
    Dim headerCell As Range
    Dim headerRow As Long
    Dim firstCol As Long, lastCol As Long, lastRow As Long
    Dim raw As Variant
    Dim r As Long, c As Long, n As Long, colCount As Long
    Dim firstLine As Long
    Dim isEmptyLine As Boolean
    Dim skipIdx As Long

    Set headerCell = FindCell(ws, ITEM_HEADER, HEADER_SEARCH_ROWS)
    If headerCell Is Nothing Then
        Err.Raise vbObjectError + 514, MSG_TITLE, "No '" & ITEM_HEADER & "' header found in the first " & _
                  HEADER_SEARCH_ROWS & " rows of sheet '" & ws.Name & "'."
    End If
    headerRow = headerCell.Row

    ' Columns: from the first to the last filled header cell
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    firstCol = 1
    If CellText(ws.Cells(headerRow, 1).Value2) = "" Then firstCol = ws.Cells(headerRow, 1).End(xlToRight).Column
    colCount = lastCol - firstCol + 1

    ReDim headers(1 To colCount)
    For c = 1 To colCount
        headers(c) = CellText(ws.Cells(headerRow, firstCol + c - 1).Value2)
    Next c
    If IndexOf(headers, CLAIM_BASIS_HEADER) = 0 Then
        Err.Raise vbObjectError + 515, MSG_TITLE, "Sheet '" & ws.Name & "' has no '" & CLAIM_BASIS_HEADER & "' column."
    End If
    skipIdx = IndexOf(headers, SKIP_IF_ZERO_HEADER)
    If skipIdx = 0 Then
        Err.Raise vbObjectError + 515, MSG_TITLE, "Sheet '" & ws.Name & "' has no '" & SKIP_IF_ZERO_HEADER & "' column."
    End If

    lastRow = LastDataRow(ws)
    If lastRow <= headerRow Then Err.Raise vbObjectError + 516, MSG_TITLE, "Sheet '" & ws.Name & "' has no claim lines."

    raw = ws.Range(ws.Cells(headerRow + 1, firstCol), ws.Cells(lastRow, lastCol)).Value2
    If Not IsArray(raw) Then raw = OneCellArray(raw)

    ' Every line with at least one filled cell, except lines with SKIP_IF_ZERO_HEADER 0 or empty
    ReDim lines(1 To UBound(raw, 1), 1 To colCount)
    n = 0
    skippedCount = 0
    For r = 1 To UBound(raw, 1)
        isEmptyLine = True
        For c = 1 To colCount
            If Not IsEmpty(raw(r, c)) Then
                If IsError(raw(r, c)) Then isEmptyLine = False Else If CStr(raw(r, c)) <> "" Then isEmptyLine = False
            End If
            If Not isEmptyLine Then Exit For
        Next c
        If Not isEmptyLine Then
            If IsZeroOrEmpty(raw(r, skipIdx)) Then
                skippedCount = skippedCount + 1
                isEmptyLine = True
            End If
        End If
        If Not isEmptyLine Then
            n = n + 1
            If firstLine = 0 Then firstLine = headerRow + r
            For c = 1 To colCount
                lines(n, c) = raw(r, c)
            Next c
        End If
    Next r
    If n = 0 And skippedCount > 0 Then
        Err.Raise vbObjectError + 516, MSG_TITLE, "All " & skippedCount & " claim lines on sheet '" & ws.Name & "' have " & _
                  SKIP_IF_ZERO_HEADER & " 0, so there is nothing to claim."
    End If
    If n = 0 Then Err.Raise vbObjectError + 516, MSG_TITLE, "Sheet '" & ws.Name & "' has no claim lines."
    lines = FirstRows(lines, n)

    formats = ColumnFormats(ws, firstLine, firstCol, lines)
End Sub

' Last row with a value in any column (0 for an empty sheet)
Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If Not lastCell Is Nothing Then LastDataRow = lastCell.Row
End Function

' The first n rows of a 2D array
Private Function FirstRows(ByRef lines As Variant, ByVal n As Long) As Variant
    Dim result As Variant
    Dim r As Long, c As Long
    If n = UBound(lines, 1) Then
        FirstRows = lines
        Exit Function
    End If
    ReDim result(1 To n, 1 To UBound(lines, 2))
    For r = 1 To n
        For c = 1 To UBound(lines, 2)
            result(r, c) = lines(r, c)
        Next c
    Next r
    FirstRows = result
End Function

' ===== Transforming =====

Private Sub TransformLines(ByRef srcHeaders() As String, ByRef srcLines As Variant, ByRef srcFormats() As String, _
                           ByVal items As Object, ByRef outHeaders() As String, ByRef outLines As Variant, _
                           ByRef outFormats() As String, ByRef noQuantityRows As Collection, _
                           ByRef countNotFound As Long, ByRef countNoPrice As Long, ByRef countNoBasis As Long)
    Dim srcCount As Long, outCount As Long, lineCount As Long
    Dim itemIdx As Long, basisIdx As Long
    Dim sourceOf() As Long          ' source column of each output column (0 = new column)
    Dim vendorCol As Long, vendorNameCol As Long, priceCol As Long, quantityCol As Long
    Dim c As Long, k As Long, r As Long
    Dim key As String
    Dim info As Variant
    Dim salesPrice As Variant
    Dim basis As Variant

    srcCount = UBound(srcHeaders)
    lineCount = UBound(srcLines, 1)
    itemIdx = IndexOf(srcHeaders, ITEM_HEADER)
    basisIdx = IndexOf(srcHeaders, CLAIM_BASIS_HEADER)

    ' The four new columns come right after Schou Item no.
    outCount = srcCount + 4
    ReDim outHeaders(1 To outCount)
    ReDim outFormats(1 To outCount)
    ReDim sourceOf(1 To outCount)
    k = 0
    For c = 1 To srcCount
        k = k + 1
        outHeaders(k) = srcHeaders(c)
        outFormats(k) = srcFormats(c)
        sourceOf(k) = c
        If c = itemIdx Then
            AddColumn outHeaders, outFormats, k, VENDOR_ID_HEADER, "@": vendorCol = k
            AddColumn outHeaders, outFormats, k, VENDOR_NAME_HEADER, "@": vendorNameCol = k
            AddColumn outHeaders, outFormats, k, SALES_PRICE_HEADER, SALES_PRICE_FORMAT: priceCol = k
            AddColumn outHeaders, outFormats, k, CLAIM_QUANTITY_HEADER, CLAIM_QUANTITY_FORMAT: quantityCol = k
        End If
    Next c

    ReDim outLines(1 To lineCount, 1 To outCount)
    Set noQuantityRows = New Collection
    For r = 1 To lineCount
        For k = 1 To outCount
            If sourceOf(k) > 0 Then outLines(r, k) = srcLines(r, sourceOf(k))
        Next k
        outLines(r, vendorCol) = ""
        outLines(r, vendorNameCol) = ""

        key = CellText(srcLines(r, itemIdx))
        salesPrice = Empty
        If key <> "" And items.Exists(key) Then
            info = items(key)
            outLines(r, vendorCol) = VendorId(CStr(info(0)))
            outLines(r, vendorNameCol) = VendorName(CStr(info(0)))
            If IsNumeric(info(1)) And CStr(info(1)) <> "" Then
                If CDbl(info(1)) > 0 Then salesPrice = CDbl(info(1))
            End If
            If IsEmpty(salesPrice) Then countNoPrice = countNoPrice + 1
        Else
            countNotFound = countNotFound + 1
        End If
        outLines(r, priceCol) = salesPrice

        basis = srcLines(r, basisIdx)
        If Not IsEmpty(salesPrice) Then
            If IsError(basis) Or IsEmpty(basis) Or VarType(basis) = vbString Then
                countNoBasis = countNoBasis + 1
            Else
                outLines(r, quantityCol) = ClaimQuantity(CDbl(basis), CDbl(salesPrice))
            End If
        End If
        If IsEmpty(outLines(r, quantityCol)) Then noQuantityRows.Add r
    Next r
End Sub

' ROUNDUP(basis * EUR_TO_DKK / (salesPrice * SALES_PRICE_FACTOR), 0). Rounded to 9 decimals first, so a
' result like 12.0000000001 (floating point) gives 12 and not 13.
Private Function ClaimQuantity(ByVal basis As Double, ByVal salesPrice As Double) As Double
    ClaimQuantity = Application.WorksheetFunction.RoundUp( _
        Application.WorksheetFunction.Round(basis * EUR_TO_DKK / (salesPrice * SALES_PRICE_FACTOR), 9), 0)
End Function

Private Sub AddColumn(ByRef headers() As String, ByRef formats() As String, ByRef k As Long, _
                      ByVal header As String, ByVal columnFormat As String)
    k = k + 1
    headers(k) = header
    formats(k) = columnFormat
End Sub
