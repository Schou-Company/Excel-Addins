Attribute VB_Name = "jyskFormatting"
Option Explicit

' Turns a JYSK packaging file into the same roi_data_table that format_data_roi creates,
' so the data_validation and createcsv macros can be used on it afterwards.
' Translations come from the "jysk_translation" sheet of this add-in.
' Two layouts are recognised by their headers:
' - JYSK packaging file: Handling unit lines are per master carton, so their measure is divided by the
'   master carton quantity from the NetSuite item master list, which the user exports and picks.
' - Schou pack data export: Kolli - DK lines are per carton, so their measure is divided by the
'   Colli size of the same row. "#" means an empty value, and the Fraction type is cut off at
'   20 characters, so it is matched to the start of the material names.

Private Const ROI_SHEET_NAME As String = "roi_data"
Private Const ROI_TABLE_NAME As String = "roi_data_table"
Private Const EXCISE_VALUE As String = "WEEE Packaging Batteries"
Private Const NO_PACKAGING_DETAIL As String = "Inner Box"
Private Const NO_PACKAGING_SUBTYPE As String = "NO PACKAGING"

'--- Layouts
Private Const LAYOUT_JYSK As String = "JYSK packaging file"
Private Const LAYOUT_SCHOU_PACK As String = "Schou pack data"
Private Const SCHOU_PACK_CARTON_USAGE As String = "Kolli - DK"
Private Const EMPTY_MARKER As String = "#"

'--- Handling unit lines: Measure = Quantity * Weight / quantity_per_master_carton
Private Const HANDLING_UNIT_USAGE As String = "Handling unit"
' NetSuite saved search "POWERBI MANUAL Item master list"
Private Const SAVED_SEARCH_URL As String = "https://7046381.app.netsuite.com/app/common/search/searchresults.nl?searchid=4136&whence="
Private Const NS_ITEM_HEADER As String = "sku_reference_schou"
Private Const NS_MASTER_CARTON_HEADER As String = "quantity_per_master_carton"
Private Const NS_HEADER_SEARCH_ROWS As Long = 5
Private Const MAX_LISTED_ITEMS As Long = 10     ' items listed in the message, the rest are counted

' group array positions
Private Const G_ITEM As Long = 0
Private Const G_DETAIL As Long = 1
Private Const G_SUBTYPE As Long = 2
Private Const G_DEFINITION As Long = 3
Private Const G_UNIT As Long = 4
Private Const G_MEASURE As Long = 5
Private Const G_RECYCLED_WEIGHT As Long = 6
Private Const G_HAS_MEASURE As Long = 7

Sub format_jysk_data_main()

    Dim workingBook     As Workbook
    Dim sourceSheet     As Worksheet
    Dim roiSheet        As Worksheet
    Dim cols            As Object
    Dim missingHeaders  As String
    Dim outputData      As Variant
    Dim itemCount       As Long
    Dim warnings        As Collection
    Dim warningText     As String
    Dim replaceRoiSheet As Boolean
    Dim tableSheet      As String
    Dim itemFile        As String
    Dim masterCartonQty As Object
    Dim errorText       As String
    Dim layoutName      As String
    Dim Ans             'Answer
    Dim i               As Long

    Set workingBook = ActiveWorkbook
    Set sourceSheet = workingBook.ActiveSheet

    '--- Check that the active sheet is a JYSK packaging file or a Schou pack data export
    Set cols = GetJyskColumns(sourceSheet, layoutName, missingHeaders)
    If missingHeaders <> "" Then
        MsgBox "The active sheet [" & sourceSheet.Name & "] does not look like a JYSK packaging file " & _
               "or a Schou pack data export." & vbCrLf & _
               "Closest match: " & layoutName & ", missing column(s): " & missingHeaders, vbCritical
        Exit Sub
    End If

    Ans = MsgBox("Are you sure you want to transform the JYSK packaging data (" & layoutName & ") on sheet [" & _
                 sourceSheet.Name & "]?", vbYesNo)
    If Ans = vbNo Then Exit Sub

    '--- Table names are unique per workbook, so an earlier result has to be removed first
    '    (it is deleted only when the new data is ready, so cancelling later keeps it)
    If SheetExists(workingBook, ROI_SHEET_NAME) Then
        Ans = MsgBox("Sheet [" & ROI_SHEET_NAME & "] already exists in this workbook. Do you want to replace it?", vbYesNo)
        If Ans = vbNo Then Exit Sub
        replaceRoiSheet = True
    End If

    tableSheet = TableSheetName(workingBook, ROI_TABLE_NAME)
    If tableSheet <> "" And Not (replaceRoiSheet And StrComp(tableSheet, ROI_SHEET_NAME, vbTextCompare) = 0) Then
        MsgBox "This workbook already contains a table named [" & ROI_TABLE_NAME & "] on sheet [" & _
               tableSheet & "]. Remove it before formatting the JYSK data.", vbCritical
        Exit Sub
    End If

    '--- Master carton quantities from the NetSuite item master list
    '    (the Schou pack data export has its own Colli size column)
    If layoutName = LAYOUT_JYSK Then
        itemFile = AskForItemExport()
        If itemFile = "" Then Exit Sub
        Application.StatusBar = "Reading the NetSuite export..."
        Set masterCartonQty = ReadMasterCartonQty(itemFile, errorText)
        Application.StatusBar = False
        If masterCartonQty Is Nothing Then
            MsgBox errorText, vbCritical
            Exit Sub
        End If
    Else
        Set masterCartonQty = CreateObject("Scripting.Dictionary")
    End If

    '--- Translate, multiply and group the JYSK lines
    Set warnings = New Collection
    Application.StatusBar = "Formatting the JYSK packaging data..."
    outputData = TransformJyskData(sourceSheet, cols, layoutName, masterCartonQty, warnings, itemCount)
    Application.StatusBar = False
    If IsEmpty(outputData) Then
        MsgBox "No article lines found on sheet [" & sourceSheet.Name & "].", vbExclamation
        Exit Sub
    End If

    If replaceRoiSheet Then
        Application.DisplayAlerts = False
        workingBook.Sheets(ROI_SHEET_NAME).Delete
        Application.DisplayAlerts = True
    End If

    '--- Write the result to a new sheet
    Application.ScreenUpdating = False
    Set roiSheet = workingBook.Worksheets.Add(After:=sourceSheet)
    roiSheet.Name = ROI_SHEET_NAME
    roiSheet.Range("A1").Resize(UBound(outputData, 1), UBound(outputData, 2)).Value = outputData

    Call FormatRoiSheet(roiSheet, UBound(outputData, 1), UBound(outputData, 2))
    Application.ScreenUpdating = True

    '--- Report
    For i = 1 To warnings.Count
        warningText = warningText & vbCrLf & "- " & warnings(i)
    Next i

    If warningText = "" Then
        MsgBox "JYSK packaging data formatted: " & UBound(outputData, 1) - 1 & " lines created for " & _
               itemCount & " item(s) on sheet [" & ROI_SHEET_NAME & "].", vbInformation
    Else
        MsgBox "JYSK packaging data formatted: " & UBound(outputData, 1) - 1 & " lines created for " & _
               itemCount & " item(s) on sheet [" & ROI_SHEET_NAME & "]." & vbCrLf & vbCrLf & _
               "Please check the following:" & warningText, vbExclamation
    End If

End Sub

'--- Builds the roi_data_table with the same formatting, guide, dropdowns and validation as format_data_roi
Private Sub FormatRoiSheet(roiSheet As Worksheet, rowCount As Long, columnCount As Long)

    Dim datarange As Range

    roiSheet.Activate
    Set datarange = roiSheet.Range(roiSheet.Cells(1, 1), roiSheet.Cells(rowCount, columnCount))

    roiSheet.ListObjects.Add(xlSrcRange, datarange, , xlYes).Name = ROI_TABLE_NAME
    roiSheet.ListObjects(ROI_TABLE_NAME).TableStyle = "TableStyleMedium1"

    With roiSheet.Range(ROI_TABLE_NAME & "[[Item Number]:[IEC]]")
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With

    Call ThisWorkbook.AddingUsefulInfo
    roiSheet.Range("A20").Select
    ActiveWindow.FreezePanes = True
    roiSheet.Range("A1").Select

    ' the dropdown tables may already be in the workbook from an earlier run
    If Not SheetExists(roiSheet.Parent, "dropdown_tables") Then
        Call ThisWorkbook.CreateDropdownTables
    End If
    ' the JYSK file's own "Lists" sheet is hidden, so the copy does not always land last
    roiSheet.Parent.Sheets("dropdown_tables").Visible = xlSheetHidden

    ' copying and hiding the dropdown sheet changes the active sheet
    roiSheet.Activate
    Call ThisWorkbook.SettingValidationRules
    roiSheet.Range("A1").Select

End Sub

'--- Reads the JYSK lines and returns the roi_data_table content (header row included)
'    cols: field name -> column, from GetJyskColumns
'    masterCartonQty: item number -> quantity_per_master_carton (only values above 0, JYSK layout only)
Private Function TransformJyskData(sourceSheet As Worksheet, cols As Object, layoutName As String, _
                                   masterCartonQty As Object, warnings As Collection, _
                                   ByRef itemCount As Long) As Variant

    Dim usageTranslation    As Object
    Dim materialTranslation As Object
    Dim groups              As Object
    Dim itemGroups          As Object
    Dim itemDescriptions    As Object
    Dim itemHasInnerBox     As Object
    Dim missingUsages       As Object
    Dim missingMaterials    As Object
    Dim missingMasterCarton As Object
    Dim ambiguousMaterials  As Object
    Dim materialMatch       As Variant
    Dim cartonUsage         As String
    Dim cartonQty           As Double
    Dim quantityValue       As Double
    Dim weightValue         As Double
    Dim recycledPercent     As Double
    Dim missingList         As String
    Dim listedCount         As Long
    Dim headers             As Variant
    Dim outputData          As Variant
    Dim lastRow             As Long
    Dim r                   As Long
    Dim itemNumber          As String
    Dim itemDescription     As String
    Dim usageValue          As String
    Dim materialValue       As String
    Dim detailType          As String
    Dim subtypeValue        As String
    Dim definitionValue     As String
    Dim measureUnit         As String
    Dim measureValue        As Double
    Dim recycledShare       As Double
    Dim hasMeasure          As Boolean
    Dim groupKey            As String
    Dim groupData           As Variant
    Dim itemKey             As Variant
    Dim keyItem             As Variant
    Dim rowCount            As Long
    Dim outRow              As Long

    headers = Array("Item Number", "Item Description", "Excise or WEEE", "Detail Type", "Subtype", "Definition", _
                    "Measure", "Measure Unit", "Recycled Percentage %", "Number of Batteries", _
                    "Battery Chemistry", "Battery Brand", "IEC")

    Set usageTranslation = LoadTranslation("jysk_usage_translation_table", "Usage", "type_1", "")
    Set materialTranslation = LoadTranslation("jysk_material_translation_table", "Material", "type_2", "type_3")

    Set groups = CreateObject("Scripting.Dictionary")
    Set itemGroups = CreateObject("Scripting.Dictionary")
    Set itemDescriptions = CreateObject("Scripting.Dictionary")
    Set itemHasInnerBox = CreateObject("Scripting.Dictionary")
    Set missingUsages = CreateObject("Scripting.Dictionary")
    Set missingMaterials = CreateObject("Scripting.Dictionary")
    Set missingMasterCarton = CreateObject("Scripting.Dictionary")
    Set ambiguousMaterials = CreateObject("Scripting.Dictionary")
    missingUsages.CompareMode = vbTextCompare
    missingMaterials.CompareMode = vbTextCompare
    missingMasterCarton.CompareMode = vbTextCompare
    ambiguousMaterials.CompareMode = vbTextCompare

    ' lines in this usage are per carton and are divided by the carton quantity
    If layoutName = LAYOUT_SCHOU_PACK Then
        cartonUsage = SCHOU_PACK_CARTON_USAGE
    Else
        cartonUsage = HANDLING_UNIT_USAGE
    End If

    lastRow = sourceSheet.Cells(sourceSheet.Rows.Count, cols("Article")).End(xlUp).Row

    For r = 2 To lastRow
        If FieldText(sourceSheet, r, cols, "Article") <> "" Then

            '--- 1. Article number -> Item Number
            itemNumber = "I" & UCase(FieldText(sourceSheet, r, cols, "Article"))
            itemDescription = FieldText(sourceSheet, r, cols, "Description")

            '--- 3. Usage -> Detail Type
            usageValue = FieldText(sourceSheet, r, cols, "Usage")
            detailType = ""
            If usageTranslation.Exists(usageValue) Then
                detailType = usageTranslation(usageValue)(0)
            ElseIf Not missingUsages.Exists(usageValue) Then
                missingUsages.Add usageValue, r
            End If

            '--- 4. Material -> Subtype and Definition
            materialValue = FieldText(sourceSheet, r, cols, "Material")
            subtypeValue = ""
            definitionValue = ""
            materialMatch = FindMaterial(materialTranslation, materialValue)
            If IsArray(materialMatch) Then
                subtypeValue = materialMatch(0)
                definitionValue = materialMatch(1)
            ElseIf materialMatch = "ambiguous" Then
                If Not ambiguousMaterials.Exists(materialValue) Then ambiguousMaterials.Add materialValue, r
            ElseIf Not missingMaterials.Exists(materialValue) Then
                missingMaterials.Add materialValue, r
            End If

            '--- 2. Quantity * Weight -> Measure, kg converted to g
            '       Lines per carton are divided by the carton quantity
            If cols.Exists("Weight unit") Then
                measureUnit = LCase(FieldText(sourceSheet, r, cols, "Weight unit"))
            Else
                measureUnit = "g"
            End If
            hasMeasure = ParseNumber(sourceSheet.Cells(r, cols("Quantity")).Value, quantityValue) And _
                         ParseNumber(sourceSheet.Cells(r, cols("Weight")).Value, weightValue)
            measureValue = 0
            If hasMeasure Then
                measureValue = quantityValue * weightValue
                If StrComp(usageValue, cartonUsage, vbTextCompare) = 0 Then
                    cartonQty = 0
                    If cols.Exists("Colli size") Then
                        If Not ParseNumber(sourceSheet.Cells(r, cols("Colli size")).Value, cartonQty) Then cartonQty = 0
                    ElseIf masterCartonQty.Exists(itemNumber) Then
                        cartonQty = masterCartonQty(itemNumber)
                    End If
                    If cartonQty > 0 Then
                        measureValue = measureValue / cartonQty
                    Else
                        hasMeasure = False
                        measureValue = 0
                        If Not missingMasterCarton.Exists(itemNumber) Then missingMasterCarton.Add itemNumber, r
                    End If
                End If
                If measureUnit = "kg" Then measureValue = measureValue * 1000
            Else
                warnings.Add "Row " & r & ": Quantity or Weight is not a number, Measure is left empty for item [" & itemNumber & "]."
            End If
            If measureUnit = "kg" Then measureUnit = "g"

            ' Recycled % is given as 0-100, an empty value counts as 0
            recycledShare = 0
            If ParseNumber(sourceSheet.Cells(r, cols("Recycled")).Value, recycledPercent) Then
                recycledShare = recycledPercent / 100
            End If

            '--- 5. Group identical lines and sum up the measure
            groupKey = itemNumber & "|" & detailType & "|" & subtypeValue & "|" & definitionValue & "|" & measureUnit

            If Not itemGroups.Exists(itemNumber) Then
                Set itemGroups(itemNumber) = New Collection
                itemDescriptions(itemNumber) = itemDescription
                itemHasInnerBox(itemNumber) = False
            End If
            If itemDescriptions(itemNumber) = "" Then itemDescriptions(itemNumber) = itemDescription
            If StrComp(detailType, NO_PACKAGING_DETAIL, vbTextCompare) = 0 Then itemHasInnerBox(itemNumber) = True

            If Not groups.Exists(groupKey) Then
                groups(groupKey) = Array(itemNumber, detailType, subtypeValue, definitionValue, measureUnit, 0#, 0#, False)
                itemGroups(itemNumber).Add groupKey
            End If

            groupData = groups(groupKey)
            groupData(G_MEASURE) = groupData(G_MEASURE) + measureValue
            groupData(G_RECYCLED_WEIGHT) = groupData(G_RECYCLED_WEIGHT) + measureValue * recycledShare
            If hasMeasure Then groupData(G_HAS_MEASURE) = True
            groups(groupKey) = groupData
        End If
    Next r

    itemCount = itemGroups.Count
    If itemCount = 0 Then
        TransformJyskData = Empty
        Exit Function
    End If

    '--- 6. + 7. Fill the output rows, adding an "Inner Box" / "NO PACKAGING" line per item
    rowCount = groups.Count
    For Each itemKey In itemGroups.Keys
        If Not itemHasInnerBox(itemKey) Then rowCount = rowCount + 1
    Next itemKey

    ReDim outputData(1 To rowCount + 1, 1 To UBound(headers) + 1)
    For outRow = 0 To UBound(headers)
        outputData(1, outRow + 1) = headers(outRow)
    Next outRow

    outRow = 1
    For Each itemKey In itemGroups.Keys
        For Each keyItem In itemGroups(itemKey)
            groupData = groups(keyItem)
            outRow = outRow + 1
            outputData(outRow, 1) = groupData(G_ITEM)
            outputData(outRow, 2) = itemDescriptions(itemKey)
            outputData(outRow, 3) = EXCISE_VALUE
            outputData(outRow, 4) = groupData(G_DETAIL)
            outputData(outRow, 5) = groupData(G_SUBTYPE)
            outputData(outRow, 6) = groupData(G_DEFINITION)
            outputData(outRow, 8) = groupData(G_UNIT)
            If groupData(G_HAS_MEASURE) Then
                outputData(outRow, 7) = Round(groupData(G_MEASURE), 4)
                ' weight-weighted average of the grouped lines
                If groupData(G_MEASURE) <> 0 Then
                    outputData(outRow, 9) = Round(groupData(G_RECYCLED_WEIGHT) / groupData(G_MEASURE), 4)
                Else
                    outputData(outRow, 9) = 0
                End If
            End If
        Next keyItem

        If Not itemHasInnerBox(itemKey) Then
            outRow = outRow + 1
            outputData(outRow, 1) = itemKey
            outputData(outRow, 2) = itemDescriptions(itemKey)
            outputData(outRow, 3) = EXCISE_VALUE
            outputData(outRow, 4) = NO_PACKAGING_DETAIL
            outputData(outRow, 5) = NO_PACKAGING_SUBTYPE
        End If
    Next itemKey

    '--- Report values that are missing from the translation tables
    For Each keyItem In missingUsages.Keys
        warnings.Add "Usage [" & keyItem & "] (first on row " & missingUsages(keyItem) & ") is not in the jysk_usage_translation_table. Detail Type is left empty."
    Next keyItem
    For Each keyItem In missingMaterials.Keys
        warnings.Add "Material [" & keyItem & "] (first on row " & missingMaterials(keyItem) & ") is not in the jysk_material_translation_table. Subtype and Definition are left empty."
    Next keyItem
    For Each keyItem In ambiguousMaterials.Keys
        warnings.Add "Material [" & keyItem & "] (first on row " & ambiguousMaterials(keyItem) & ") matches the start of more than one material in the jysk_material_translation_table. Subtype and Definition are left empty."
    Next keyItem
    If missingMasterCarton.Count > 0 Then
        For Each keyItem In missingMasterCarton.Keys
            If listedCount = MAX_LISTED_ITEMS Then
                missingList = missingList & " and " & missingMasterCarton.Count - listedCount & " more"
                Exit For
            End If
            missingList = missingList & IIf(listedCount = 0, "", ", ") & keyItem
            listedCount = listedCount + 1
        Next keyItem
        If layoutName = LAYOUT_SCHOU_PACK Then
            warnings.Add missingMasterCarton.Count & " item(s) have no Colli size above 0, " & _
                         "so Measure is left empty for their " & cartonUsage & " lines: " & missingList
        Else
            warnings.Add missingMasterCarton.Count & " item(s) have no " & NS_MASTER_CARTON_HEADER & " in the NetSuite export, " & _
                         "so Measure is left empty for their " & cartonUsage & " lines: " & missingList
        End If
    End If

    TransformJyskData = outputData

End Function

'--- Recognises the layout by the headers in row 1 and returns field name -> column.
'    Fields: Article, Description, Quantity, Usage, Recycled, Material, Weight,
'    plus "Weight unit" (JYSK packaging file) or "Colli size" (Schou pack data).
'    When neither layout matches, layoutName is the closest one and missingHeaders lists its missing headers.
Private Function GetJyskColumns(ws As Worksheet, ByRef layoutName As String, ByRef missingHeaders As String) As Object

    Dim sheetHeaders As Object
    Dim layouts As Variant
    Dim layoutFields As Variant
    Dim cols As Object
    Dim missingText As String
    Dim missingCount As Long
    Dim bestMissing As Long
    Dim headerName As String
    Dim lastColumn As Long
    Dim c As Long
    Dim l As Long
    Dim f As Long

    ' field name, header in the file
    layouts = Array( _
        Array(LAYOUT_JYSK, Array( _
            "Article", "Article no.", "Description", "Name", "Quantity", "Quantity", "Usage", "Usage", _
            "Recycled", "Recycled %", "Material", "Material", "Weight", "Weight", "Weight unit", "Weight unit")), _
        Array(LAYOUT_SCHOU_PACK, Array( _
            "Article", "Article number", "Description", "Article Description", _
            "Quantity", "Amount of elements (e.g. 4 corner protectors)", _
            "Usage", "Handling (Kolli - DK) or sales unit (items) - sales goes home with the customer, handling stays at store.", _
            "Recycled", "Amount of recycled in the element by weight", "Material", "Fraction type", _
            "Weight", "Packaging element in grams", "Colli size", "Colli size")))

    Set sheetHeaders = CreateObject("Scripting.Dictionary")
    sheetHeaders.CompareMode = vbTextCompare
    lastColumn = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastColumn
        headerName = CleanText(ws.Cells(1, c).Value)
        If headerName <> "" And Not sheetHeaders.Exists(headerName) Then sheetHeaders.Add headerName, c
    Next c

    bestMissing = -1
    For l = 0 To UBound(layouts)
        layoutFields = layouts(l)(1)
        Set cols = CreateObject("Scripting.Dictionary")
        cols.CompareMode = vbTextCompare
        missingText = ""
        missingCount = 0
        For f = 0 To UBound(layoutFields) Step 2
            If sheetHeaders.Exists(layoutFields(f + 1)) Then
                cols.Add layoutFields(f), sheetHeaders(layoutFields(f + 1))
            Else
                missingText = missingText & "[" & layoutFields(f + 1) & "], "
                missingCount = missingCount + 1
            End If
        Next f

        If missingCount = 0 Then
            layoutName = layouts(l)(0)
            missingHeaders = ""
            Set GetJyskColumns = cols
            Exit Function
        End If
        If bestMissing = -1 Or missingCount < bestMissing Then
            bestMissing = missingCount
            layoutName = layouts(l)(0)
            missingHeaders = Left(missingText, Len(missingText) - 2)
        End If
    Next l

    Set GetJyskColumns = Nothing

End Function

'--- Cleaned cell text of a field; the "#" placeholder of the Schou pack data export counts as empty
Private Function FieldText(ws As Worksheet, r As Long, cols As Object, fieldName As String) As String
    FieldText = CleanText(ws.Cells(r, cols(fieldName)).Value)
    If FieldText = EMPTY_MARKER Then FieldText = ""
End Function

'--- Finds a material in the material translation: an exact match first, then the one material whose name
'    starts with the text (the Schou pack data export cuts the Fraction type off at 20 characters).
'    Returns Array(type_2, type_3), "ambiguous" when several names start with the text, or Empty.
Private Function FindMaterial(materialTranslation As Object, materialValue As String) As Variant

    Dim keyItem As Variant
    Dim found As Variant

    If materialValue = "" Then Exit Function
    If materialTranslation.Exists(materialValue) Then
        FindMaterial = materialTranslation(materialValue)
        Exit Function
    End If

    For Each keyItem In materialTranslation.Keys
        If StrComp(Left(keyItem, Len(materialValue)), materialValue, vbTextCompare) = 0 Then
            If Not IsEmpty(found) Then
                FindMaterial = "ambiguous"
                Exit Function
            End If
            found = keyItem
        End If
    Next keyItem
    If Not IsEmpty(found) Then FindMaterial = materialTranslation(found)

End Function

'--- Reads a number from a cell. Text such as "8,000" or "0,500" uses a decimal comma (Schou pack data
'    export), and is read the same way whatever the regional settings of the PC are.
'    "#" and empty cells are not numbers.
Private Function ParseNumber(ByVal cellValue As Variant, ByRef result As Double) As Boolean

    Dim s As String
    Dim i As Long
    Dim oneChar As String
    Dim digitCount As Long
    Dim pointCount As Long

    result = 0
    If IsError(cellValue) Or IsEmpty(cellValue) Then Exit Function
    If VarType(cellValue) = vbDouble Or VarType(cellValue) = vbLong Or VarType(cellValue) = vbInteger _
       Or VarType(cellValue) = vbCurrency Or VarType(cellValue) = vbSingle Or VarType(cellValue) = vbDecimal Then
        result = CDbl(cellValue)
        ParseNumber = True
        Exit Function
    End If

    s = Replace(Replace(CleanText(cellValue), " ", ""), ",", ".")
    For i = 1 To Len(s)
        oneChar = Mid$(s, i, 1)
        If oneChar Like "#" Then
            digitCount = digitCount + 1
        ElseIf oneChar = "." Then
            pointCount = pointCount + 1
        ElseIf Not (oneChar = "-" And i = 1) Then
            Exit Function
        End If
    Next i
    If digitCount = 0 Or pointCount > 1 Then Exit Function

    result = Val(s)
    ParseNumber = True

End Function

'--- Loads a translation table from the jysk_translation sheet: key -> Array(value1, value2)
'    The first row wins when a key is listed more than once.
Private Function LoadTranslation(tableName As String, keyColumn As String, _
                                 valueColumn1 As String, valueColumn2 As String) As Object

    Dim dict As Object
    Dim tbl As ListObject
    Dim i As Long
    Dim keyItem As String
    Dim secondValue As String

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Set tbl = ThisWorkbook.Sheets("jysk_translation").ListObjects(tableName)
    If Not tbl.DataBodyRange Is Nothing Then
        For i = 1 To tbl.ListRows.Count
            keyItem = CleanText(tbl.DataBodyRange.Cells(i, tbl.ListColumns(keyColumn).Index).Value)
            If keyItem <> "" And Not dict.Exists(keyItem) Then
                secondValue = ""
                If valueColumn2 <> "" Then secondValue = CleanText(tbl.DataBodyRange.Cells(i, tbl.ListColumns(valueColumn2).Index).Value)
                dict.Add keyItem, Array(CleanText(tbl.DataBodyRange.Cells(i, tbl.ListColumns(valueColumn1).Index).Value), secondValue)
            End If
        Next i
    End If

    Set LoadTranslation = dict

End Function

'--- Sends the user to the NetSuite saved search and lets them pick the exported file.
'    Returns the file path, or "" when the user cancels.
Private Function AskForItemExport() As String

    Dim downloads As String

    If MsgBox("The " & HANDLING_UNIT_USAGE & " weights are divided by the master carton quantity from NetSuite." & vbCrLf & vbCrLf & _
              "You will now be taken to the NetSuite saved search with the item master list." & vbCrLf & _
              "Export it to Excel there, and save the file." & vbCrLf & _
              "In the next step, browse to the exported file.", vbOKCancel + vbInformation) = vbCancel Then Exit Function

    On Error Resume Next
    ThisWorkbook.FollowHyperlink Address:=SAVED_SEARCH_URL, NewWindow:=True
    If Err.Number <> 0 Then
        On Error GoTo 0
        MsgBox "The saved search could not be opened. Open this link in your browser:" & vbCrLf & vbCrLf & _
               SAVED_SEARCH_URL, vbExclamation
    End If
    On Error GoTo 0

    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Select the exported NetSuite item master list"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel and CSV files", "*.xls; *.xlsx; *.xlsm; *.csv"
        downloads = Environ$("USERPROFILE") & "\Downloads\"
        If Dir(downloads, vbDirectory) <> "" Then .InitialFileName = downloads
        If .Show = -1 Then AskForItemExport = .SelectedItems(1)
    End With

End Function

'--- Reads the NetSuite export: item number -> quantity_per_master_carton, only values above 0.
'    Returns Nothing (and the reason in errorText) when the file can't be used.
Private Function ReadMasterCartonQty(filePath As String, ByRef errorText As String) As Object

    Dim exportBook  As Workbook
    Dim wasOpen     As Boolean
    Dim ws          As Worksheet
    Dim headerRow   As Long
    Dim itemCol     As Long
    Dim qtyCol      As Long
    Dim lastRow     As Long
    Dim lastColumn  As Long
    Dim headerCells As Variant
    Dim items       As Variant
    Dim quantities  As Variant
    Dim dict        As Object
    Dim keyItem     As String
    Dim r           As Long
    Dim c           As Long

    On Error GoTo Failed
    For Each exportBook In Application.Workbooks
        If StrComp(exportBook.FullName, filePath, vbTextCompare) = 0 Then
            wasOpen = True
            Exit For
        End If
    Next exportBook
    If Not wasOpen Then
        Set exportBook = Workbooks.Open(fileName:=filePath, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    End If
    Set ws = exportBook.Worksheets(1)

    '--- Header row: the first of the top rows with sku_reference_schou
    lastColumn = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    headerCells = ws.Range("A1").Resize(NS_HEADER_SEARCH_ROWS, lastColumn).Value
    For r = 1 To NS_HEADER_SEARCH_ROWS
        itemCol = 0
        qtyCol = 0
        For c = 1 To lastColumn
            If StrComp(CleanText(headerCells(r, c)), NS_ITEM_HEADER, vbTextCompare) = 0 Then itemCol = c
            If StrComp(CleanText(headerCells(r, c)), NS_MASTER_CARTON_HEADER, vbTextCompare) = 0 Then qtyCol = c
        Next c
        If itemCol > 0 Then
            headerRow = r
            Exit For
        End If
    Next r

    If headerRow = 0 Or qtyCol = 0 Then
        errorText = "The file [" & exportBook.Name & "] has no [" & IIf(headerRow = 0, NS_ITEM_HEADER, NS_MASTER_CARTON_HEADER) & _
                    "] column." & vbCrLf & "Make sure you picked the export of the NetSuite item master list (saved search 4136)."
        GoTo Done
    End If

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastRow <= headerRow Then
        errorText = "The file [" & exportBook.Name & "] has no items."
        GoTo Done
    End If
    ' two rows at least, so the values always come back as an array
    items = ws.Range(ws.Cells(headerRow, itemCol), ws.Cells(lastRow, itemCol)).Value
    quantities = ws.Range(ws.Cells(headerRow, qtyCol), ws.Cells(lastRow, qtyCol)).Value

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare
    For r = 2 To UBound(items, 1)
        keyItem = CleanText(items(r, 1))
        If keyItem <> "" And Not dict.Exists(keyItem) And IsNumberValue(quantities(r, 1)) Then
            If CDbl(quantities(r, 1)) > 0 Then dict.Add keyItem, CDbl(quantities(r, 1))
        End If
    Next r
    Set ReadMasterCartonQty = dict

Done:
    On Error Resume Next
    If Not exportBook Is Nothing And Not wasOpen Then exportBook.Close SaveChanges:=False
    Exit Function

Failed:
    errorText = "The NetSuite export could not be read: " & Err.Description
    Set ReadMasterCartonQty = Nothing
    Resume Done

End Function

'--- Trims a cell value, including tabs, line breaks and non-breaking spaces
Private Function CleanText(ByVal cellValue As Variant) As String
    Dim s As String

    If IsError(cellValue) Then Exit Function
    s = CStr(cellValue)
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, Chr(160), " ")
    CleanText = Application.WorksheetFunction.Trim(s)
End Function

Private Function IsNumberValue(ByVal cellValue As Variant) As Boolean
    If IsError(cellValue) Or IsEmpty(cellValue) Then Exit Function
    If Trim(CStr(cellValue)) = "" Then Exit Function
    IsNumberValue = IsNumeric(cellValue)
End Function

Private Function SheetExists(wb As Workbook, sheetName As String) As Boolean
    Dim sh As Object
    For Each sh In wb.Sheets
        If StrComp(sh.Name, sheetName, vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next sh
End Function

'--- Returns the name of the sheet holding the given table, or "" if the workbook has no such table
Private Function TableSheetName(wb As Workbook, tableName As String) As String
    Dim ws As Worksheet
    Dim lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                TableSheetName = ws.Name
                Exit Function
            End If
        Next lo
    Next ws
End Function


