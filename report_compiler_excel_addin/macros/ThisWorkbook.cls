VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Public Sub ReportFormatting(control As IRibbonControl)
'
' Macro1 Macro
'

'

Dim data_range      As Range
Dim newsheet        As Worksheet
Dim workingbook     As String
Dim netsuiteReportDataSheet     As String
Dim xlamname        As String
Dim Ans         'Answer
Ans = MsgBox("Are you sure you want to transform the report data?", vbYesNo)

If Ans = vbNo Then
    End
Else
End If


workingbook = ActiveWorkbook.Name
xlamname = ThisWorkbook.Name
netsuiteReportDataSheet = Workbooks(workingbook).Sheets(1).Name

'On Error GoTo Errorcatch
On Error Resume Next

    Set newsheet = Workbooks(workingbook).Worksheets.Add(After:=Workbooks(workingbook).Sheets(1))
    newsheet.Name = "PivotSheet"
    Workbooks(workingbook).Sheets(netsuiteReportDataSheet).Select
    Workbooks(workingbook).Sheets(netsuiteReportDataSheet).Activate
    Range("A1").Select
    ActiveCell.CurrentRegion.Select
    Set data_range = Selection
    ' Add the selected range as a table
    With Workbooks(workingbook).Sheets(netsuiteReportDataSheet).ListObjects.Add(xlSrcRange, data_range, , xlYes)
        .Name = "Table1"
    End With
    'create the pivot table
    Workbooks(workingbook).PivotCaches.Create(SourceType:=xlDatabase, SourceData:= _
        "Table1", Version:=8).CreatePivotTable TableDestination:="PivotSheet!R13C1", _
        tableName:="PivotTable1", DefaultVersion:=8
        
    Workbooks(workingbook).Sheets("PivotSheet").Select
    'Cells(19, 1).Select
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1")
        .ColumnGrand = True
        .HasAutoFormat = True
        .DisplayErrorString = False
        .DisplayNullString = True
        .EnableDrilldown = True
        .ErrorString = ""
        .MergeLabels = False
        .NullString = ""
        .PageFieldOrder = 2
        .PageFieldWrapCount = 0
        .PreserveFormatting = True
        .RowGrand = True
        .SaveData = True
        .PrintTitles = False
        .RepeatItemsOnEachPrintedPage = True
        .TotalsAnnotation = False
        .CompactRowIndent = 1
        .InGridDropZones = False
        .DisplayFieldCaptions = True
        .DisplayMemberPropertyTooltips = False
        .DisplayContextTooltips = True
        .ShowDrillIndicators = True
        .PrintDrillIndicators = False
        .AllowMultipleFilters = False
        .SortUsingCustomLists = True
        .FieldListSortAscending = False
        .ShowValuesRow = False
        .CalculatedMembersInFilters = False
        .RowAxisLayout xlCompactRow
    End With
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").pivotCache
        .RefreshOnFileOpen = False
        .MissingItemsLimit = xlMissingItemsDefault
    End With
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").RepeatAllLabels xlRepeatLabels
    
'adding table fields
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Detail type")
        .Orientation = xlRowField
        .Position = 1
    End With
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Subtype")
        .Orientation = xlRowField
        .Position = 2
    End With
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Definition")
        .Orientation = xlRowField
        .Position = 3
    End With
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Battery chemistry")
        .Orientation = xlRowField
        .Position = 4
    End With
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Measure unit")
        .Orientation = xlRowField
        .Position = 5
    End With
   
'more pivot fields details and settings for the values fields
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").AddDataField Workbooks(workingbook).Sheets("PivotSheet").PivotTables( _
        "PivotTable1").PivotFields("Total Measure (in Measure unit)"), _
        "Sum of Total Measure (in Measure unit)", xlSum
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").AddDataField Workbooks(workingbook).Sheets("PivotSheet").PivotTables( _
        "PivotTable1").PivotFields("Total number of units sold (pcs)"), _
        "Sum of Total number of units sold (pcs)", xlSum
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").AddDataField Workbooks(workingbook).Sheets("PivotSheet").PivotTables( _
        "PivotTable1").PivotFields("Number of batteries (pcs)"), _
        "Sum of Number of batteries (pcs)", xlSum
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").AddDataField Workbooks(workingbook).Sheets("PivotSheet").PivotTables( _
        "PivotTable1").PivotFields("Sold product net weight (kg)"), _
        "Sum of Sold product net weight (kg)", xlSum
'selecting the pivot table
    Workbooks(workingbook).Sheets("PivotSheet").Range("A29").Select
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").RepeatAllLabels xlRepeatLabels
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1")
        .ColumnGrand = False
        .RowGrand = False
    End With
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Internal ID").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Fulfilment date"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Customer").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Document Number"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Duty Type").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Subsidiary").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Sold-to country"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("SKU").Subtotals = Array( _
        False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Item description"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Product brand").Subtotals _
        = Array(False, False, False, False, False, False, False, False, False, False, False, False _
        )
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Detail type").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Subtype").Subtotals = Array _
        (False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Definition").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields( _
        "Total number of units sold (pcs)").Subtotals = Array(False, False, False, False, _
        False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Number of batteries (pcs)") _
        .Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields( _
        "Sold product net weight (kg)").Subtotals = Array(False, False, False, False, False _
        , False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields( _
        "Sold product gross weight (kg)").Subtotals = Array(False, False, False, False, _
        False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Battery chemistry"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Measure").Subtotals = Array _
        (False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields( _
        "Total Measure (in Measure unit)").Subtotals = Array(False, False, False, False, _
        False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Measure unit").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("IEC").Subtotals = Array( _
        False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Battery brand").Subtotals _
        = Array(False, False, False, False, False, False, False, False, False, False, False, False _
        )
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Department").Subtotals = _
        Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Item Responsible"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Customer exclusive"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Item category").Subtotals _
        = Array(False, False, False, False, False, False, False, False, False, False, False, False _
        )
    Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1").PivotFields("Item subcategory"). _
        Subtotals = Array(False, False, False, False, False, False, False, False, False, False, _
        False, False)
    With Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1")
        .InGridDropZones = True
        .RowAxisLayout xlTabularRow
    End With

'autofitting columns
    Workbooks(workingbook).Sheets("PivotSheet").Columns("A:CU").EntireColumn.AutoFit


    
'adding slicers
'sold-to country
    Workbooks(workingbook).SlicerCaches.Add2(Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1"), _
    "Sold-to country").Slicers.Add Workbooks(workingbook).Sheets("PivotSheet"), , "Sold-to country", "Sold-to country", 0, _
    0, 144, 45
'customer exclusive
    Workbooks(workingbook).SlicerCaches.Add2(Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1"), _
        "Customer exclusive").Slicers.Add Workbooks(workingbook).Sheets("PivotSheet"), , "Customer exclusive", _
        "Customer exclusive", 50, 0, 144, 60
'detail type
    Workbooks(workingbook).SlicerCaches.Add2(Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1"), _
        "Detail type").Slicers.Add Workbooks(workingbook).Sheets("PivotSheet"), , "Detail type", "Detail type", 0, _
        150, 144, 110
'subtype
    Workbooks(workingbook).SlicerCaches.Add2(Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1"), _
        "Subtype").Slicers.Add Workbooks(workingbook).Sheets("PivotSheet"), , "Subtype", "Subtype", 0, 300, 288 _
        , 110
    Workbooks(workingbook).SlicerCaches("Slicer_Subtype").Slicers("Subtype"). _
        NumberOfColumns = 2
    'following line is for danish language support
    Workbooks(workingbook).SlicerCaches("Udsnit_Subtype").Slicers("Subtype"). _
        NumberOfColumns = 2
        
'definition
    Workbooks(workingbook).SlicerCaches.Add2(Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1"), _
        "Definition").Slicers.Add Workbooks(workingbook).Sheets("PivotSheet"), , "Definition", "Definition", 0, _
        595, 400, 110
    Workbooks(workingbook).SlicerCaches("Slicer_Definition").Slicers("Definition"). _
        NumberOfColumns = 3
        'next line for danish language support
    Workbooks(workingbook).SlicerCaches("Udsnit_Definition").Slicers("Definition"). _
        NumberOfColumns = 3
    'Workbooks(workingbook).Sheets("PivotSheet").Shapes("Definition").ScaleWidth 2.8385416667, msoFalse, _
        msoScaleFromTopLeft
'battery chemistry
    Workbooks(workingbook).SlicerCaches.Add2(Workbooks(workingbook).Sheets("PivotSheet").PivotTables("PivotTable1"), _
        "Battery chemistry").Slicers.Add Workbooks(workingbook).Sheets("PivotSheet"), , "Battery chemistry", _
        "Battery chemistry", 0, 1000, 400, 110
    Workbooks(workingbook).SlicerCaches("Slicer_Battery_chemistry").Slicers( _
        "Battery chemistry").NumberOfColumns = 2
        'next for danish language support
    Workbooks(workingbook).SlicerCaches("Udsnit_Battery_chemistry").Slicers( _
        "Battery chemistry").NumberOfColumns = 2
    'Workbooks(workingbook).Sheets("PivotSheet").Shapes("Battery chemistry").ScaleWidth 2.578125, msoFalse, _
        msoScaleFromTopLeft



'slicer properties for not showing unavailable data
'detail type
    With Workbooks(workingbook).SlicerCaches("Slicer_Detail_type").Slicers("Detail type")
        .Caption = "Detail type"
        .DisplayHeader = True
        .SlicerCache.CrossFilterType = xlSlicerCrossFilterHideButtonsWithNoData
        .SlicerCache.SortItems = xlSlicerSortAscending
        .SlicerCache.SortUsingCustomLists = True
        .SlicerCache.ShowAllItems = True
    End With
'subtype
    With Workbooks(workingbook).SlicerCaches("Slicer_Subtype").Slicers("Subtype")
        .Caption = "Subtype"
        .DisplayHeader = True
        .SlicerCache.CrossFilterType = xlSlicerCrossFilterHideButtonsWithNoData
        .SlicerCache.SortItems = xlSlicerSortAscending
        .SlicerCache.SortUsingCustomLists = True
        .SlicerCache.ShowAllItems = True
    End With
'definition
    With Workbooks(workingbook).SlicerCaches("Slicer_Definition").Slicers("Definition")
        .Caption = "Definition"
        .DisplayHeader = True
        .SlicerCache.CrossFilterType = xlSlicerCrossFilterHideButtonsWithNoData
        .SlicerCache.SortItems = xlSlicerSortAscending
        .SlicerCache.SortUsingCustomLists = True
        .SlicerCache.ShowAllItems = True
    End With
'battery chemistry
    With Workbooks(workingbook).SlicerCaches("Slicer_Battery_chemistry").Slicers("Battery chemistry")
        .Caption = "Battery chemistry"
        .DisplayHeader = True
        .SlicerCache.CrossFilterType = xlSlicerCrossFilterHideButtonsWithNoData
        .SlicerCache.SortItems = xlSlicerSortAscending
        .SlicerCache.SortUsingCustomLists = True
        .SlicerCache.ShowAllItems = True
    End With
   
'formatting the number columns with 1000marked decimals
    'Workbooks(workingbook).Sheets("PivotSheet").Range("F:F,G:G,I:I").Style = "Comma"
    
    ' added 18/05/2026, more robust formatting setting for the value columns

    With Workbooks(workingbook).Worksheets("PivotSheet").PivotTables("PivotTable1")
    
        .DataFields("Sum of Total Measure (in Measure unit)").NumberFormat = "#,##0.00"
        .DataFields("Sum of Total number of units sold (pcs)").NumberFormat = "#,##0"
        .DataFields("Sum of Number of batteries (pcs)").NumberFormat = "#,##0"
        .DataFields("Sum of Sold product net weight (kg)").NumberFormat = "#,##0.00"
    
    End With

    
    Workbooks(workingbook).Sheets("PivotSheet").Range("A1").Select

    
    SaveForm.Show
    
Errorcatch:
    'MsgBox Err.Description
    
End Sub
Sub ShowSaveForm(control As IRibbonControl)
    
    SaveForm.Show

End Sub

Sub jemOgFixPackagingReport(control As IRibbonControl)

    Dim workingbook As String
    Dim xlamname As String
    Dim netsuiteReportDataSheet As String
    Dim templateSheet As String
    Dim translateSheet As String
    Dim translateTable As String

    workingbook = ActiveWorkbook.Name
    xlamname = ThisWorkbook.Name
    netsuiteReportDataSheet = Workbooks(workingbook).Sheets(1).Name
    templateSheet = Workbooks(xlamname).Sheets("jfPackagingTemplate").Name
    translateSheet = Workbooks(xlamname).Sheets("jfPackagingTranslate").Name
    translateTable = "jfPackagingTranslateTable"

    ' -- 1. Copy template sheet to workingbook ---------------------------------
    Dim wb As Workbook
    Dim xlam As Workbook
    Set wb = Workbooks(workingbook)
    Set xlam = Workbooks(xlamname)

    Const OUTPUT_SHEET_NAME As String = "JF packaging"
    Const ERRORS_SHEET_NAME As String = "JF packaging errors"

    ' Remove existing output sheet if present
    Application.DisplayAlerts = False
    Dim ws As Worksheet
    For Each ws In wb.Sheets
        If ws.Name = OUTPUT_SHEET_NAME Then
            ws.Delete
            Exit For
        End If
    Next ws
    Application.DisplayAlerts = True

    ' Copy template as last sheet
    xlam.Sheets(templateSheet).Copy After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = OUTPUT_SHEET_NAME

    Dim outSheet As Worksheet
    Set outSheet = wb.Sheets(OUTPUT_SHEET_NAME)

    ' -- 2. Reference the translate table --------------------------------------
    Dim tblTranslate As ListObject
    Set tblTranslate = xlam.Sheets(translateSheet).ListObjects(translateTable)

    ' -- 3. Reference Table1 in the workingbook --------------------------------
    Dim tblData As ListObject
    Set tblData = wb.Sheets(netsuiteReportDataSheet).ListObjects("Table1")

    ' -- 4. Build translate dictionary from the translate table -----------------
    Dim dictTranslate As Object
    Set dictTranslate = CreateObject("Scripting.Dictionary")
    dictTranslate.CompareMode = vbTextCompare

    Dim trLookupCol As ListColumn
    Dim trValueCol As ListColumn
    Set trLookupCol = tblTranslate.ListColumns("LookupString")
    Set trValueCol = tblTranslate.ListColumns("Translated Value")

    Dim r As Long
    For r = 1 To tblTranslate.ListRows.Count
        Dim trKey As String
        trKey = CStr(tblTranslate.DataBodyRange(r, trLookupCol.Index).Value)
        If trKey <> "" And Not dictTranslate.Exists(trKey) Then
            dictTranslate(trKey) = CStr(tblTranslate.DataBodyRange(r, trValueCol.Index).Value)
        End If
    Next r

    ' -- 5. Loop through Table1 and aggregate ----------------------------------
    Dim dictWeight As Object
    Set dictWeight = CreateObject("Scripting.Dictionary")
    dictWeight.CompareMode = vbTextCompare

    Dim dictErrors As Object
    Set dictErrors = CreateObject("Scripting.Dictionary")
    dictErrors.CompareMode = vbTextCompare

    ' Column references in Table1
    Dim colDetailType   As ListColumn
    Dim colSubtype      As ListColumn
    Dim colDefinition   As ListColumn
    Dim colTotalMeasure As ListColumn

    Set colDetailType = tblData.ListColumns("Detail Type")
    Set colSubtype = tblData.ListColumns("Subtype")
    Set colDefinition = tblData.ListColumns("Definition")
    Set colTotalMeasure = tblData.ListColumns("Total Measure (in Measure unit)")

    Dim i As Long
    For i = 1 To tblData.ListRows.Count

        If StrComp(CStr(tblData.DataBodyRange(i, colDetailType.Index).Value), "Item Packing", vbTextCompare) <> 0 Then
            GoTo NextRow
        End If

        Dim subtypeVal  As String
        Dim defVal      As String
        Dim detTypeVal  As String
        detTypeVal = CStr(tblData.DataBodyRange(i, colDetailType.Index).Value)
        subtypeVal = CStr(tblData.DataBodyRange(i, colSubtype.Index).Value)
        defVal = CStr(tblData.DataBodyRange(i, colDefinition.Index).Value)

        Dim lookupKey As String
        lookupKey = Trim(detTypeVal & subtypeVal & defVal)

        Dim translatedVal As String
        If dictTranslate.Exists(lookupKey) Then
            translatedVal = dictTranslate(lookupKey)
        Else
            If Not dictErrors.Exists(lookupKey) Then
                dictErrors(lookupKey) = True
            End If
            GoTo NextRow
        End If

        Dim measureVal As Double
        measureVal = ToDouble(tblData.DataBodyRange(i, colTotalMeasure.Index).Value)

        If dictWeight.Exists(translatedVal) Then
            dictWeight(translatedVal) = dictWeight(translatedVal) + measureVal
        Else
            dictWeight(translatedVal) = measureVal
        End If

NextRow:
    Next i

    ' -- 6. Write aggregated values to the output sheet ------------------------
    ' Translated values are matched against column A; totals (in kg) go in column C
    Dim lastOutRow As Long
    lastOutRow = outSheet.Cells(outSheet.Rows.Count, "A").End(xlUp).Row

    Dim outRow As Long
    For outRow = 1 To lastOutRow
        Dim cellVal As String
        cellVal = CStr(outSheet.Cells(outRow, "A").Value)
        If dictWeight.Exists(cellVal) Then
            outSheet.Cells(outRow, "B").Value = dictWeight(cellVal) / 1000  ' grams -> kg
        End If
    Next outRow

    ' -- 7. Create error sheet with unmatched lookup keys ---------------------
    Application.DisplayAlerts = False
    For Each ws In wb.Sheets
        If ws.Name = ERRORS_SHEET_NAME Then
            ws.Delete
            Exit For
        End If
    Next ws
    Application.DisplayAlerts = True

    If dictErrors.Count > 0 Then
        Dim errSheet As Worksheet
        Set errSheet = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        errSheet.Name = ERRORS_SHEET_NAME

        errSheet.Cells(1, 1).Value = "Unmatched Lookup Keys"
        errSheet.Cells(1, 1).Font.Bold = True

        Dim errRow As Long
        errRow = 2
        Dim errKey As Variant
        For Each errKey In dictErrors.keys
            errSheet.Cells(errRow, 1).Value = errKey
            errRow = errRow + 1
        Next errKey

        errSheet.Columns("A").AutoFit
        MsgBox dictErrors.Count & " lookup key(s) were not found in the translate table." & vbCrLf & _
               "See the '" & ERRORS_SHEET_NAME & "' sheet for details.", vbExclamation, "Lookup Warnings"
    Else
        MsgBox "Report completed successfully. No lookup errors.", vbInformation, "Done"
    End If

End Sub

Sub display_info(control As IRibbonControl)
    frmInfo.Show
End Sub



Sub jemOgFixWeeeAndBatteriesReport(control As IRibbonControl)
    Dim workingbook As String
    Dim xlamname As String
    Dim netsuiteReportDataSheet As String
    Dim templateSheet As String
    Dim translateSheet As String
    Dim translateTable As String
    
    workingbook = ActiveWorkbook.Name
    xlamname = ThisWorkbook.Name
    netsuiteReportDataSheet = Workbooks(workingbook).Sheets(1).Name
    templateSheet = Workbooks(xlamname).Sheets("jfWeeeBatteryTemplate").Name
    translateSheet = Workbooks(xlamname).Sheets("jfWeeeBatteryTranslate").Name
    translateTable = "jfWeeeTranslateTable"
    
    ' -- 1. Copy template sheet to workingbook ----------------------------------
    Dim wb As Workbook
    Dim xlam As Workbook
    Set wb = Workbooks(workingbook)
    Set xlam = Workbooks(xlamname)
    
    Const OUTPUT_SHEET_NAME As String = "JF weee + bat"
    Const ERRORS_SHEET_NAME As String = "JF lookup errors"
    
    ' Remove existing output sheet if present
    Application.DisplayAlerts = False
    Dim ws As Worksheet
    For Each ws In wb.Sheets
        If ws.Name = OUTPUT_SHEET_NAME Then
            ws.Delete
            Exit For
        End If
    Next ws
    Application.DisplayAlerts = True
    
    ' Copy template as last sheet
    xlam.Sheets(templateSheet).Copy After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = OUTPUT_SHEET_NAME
    
    Dim outSheet As Worksheet
    Set outSheet = wb.Sheets(OUTPUT_SHEET_NAME)
    
    ' -- 2. Reference the translate table --------------------------------------
    Dim tblTranslate As ListObject
    Set tblTranslate = xlam.Sheets(translateSheet).ListObjects(translateTable)
    
    ' -- 3. Reference Table1 in the workingbook --------------------------------
    Dim tblData As ListObject
    Set tblData = wb.Sheets(netsuiteReportDataSheet).ListObjects("Table1")
    
    ' -- 4. Loop through Table1 and aggregate ----------------------------------
    ' We use two Scripting.Dictionary objects:
    '   dictUnits  -> translatedValue => numberOfProducts (Long)
    '   dictWeight -> translatedValue => totalWeight (Double)
    Dim dictUnits  As Object
    Dim dictWeight As Object
    Set dictUnits = CreateObject("Scripting.Dictionary")
    Set dictWeight = CreateObject("Scripting.Dictionary")
    
    ' Also track lookup values that had no match
    Dim dictErrors As Object
    Set dictErrors = CreateObject("Scripting.Dictionary")
    
    ' Column references in Table1
    Dim colDetailType    As ListColumn
    Dim colSubtype       As ListColumn
    Dim colDefinition    As ListColumn
    Dim colBatteryChem   As ListColumn
    Dim colUnits         As ListColumn
    Dim colNetWeight     As ListColumn
    Dim colNumBatteries  As ListColumn
    Dim colTotalMeasure  As ListColumn
    
    Set colDetailType = tblData.ListColumns("Detail type")
    Set colSubtype = tblData.ListColumns("Subtype")
    Set colDefinition = tblData.ListColumns("Definition")
    Set colBatteryChem = tblData.ListColumns("Battery chemistry")
    Set colUnits = tblData.ListColumns("Total number of units sold (pcs)")
    Set colNetWeight = tblData.ListColumns("Sold product net weight (kg)")
    Set colNumBatteries = tblData.ListColumns("Number of batteries (pcs)")
    Set colTotalMeasure = tblData.ListColumns("Total Measure (in Measure unit)")
    
    ' Build a fast lookup dictionary from the translate table
    Dim dictTranslate As Object
    Set dictTranslate = CreateObject("Scripting.Dictionary")
    
    Dim trRow As ListRow
    Dim trLookupCol As ListColumn
    Dim trValueCol  As ListColumn
    Set trLookupCol = tblTranslate.ListColumns("LookupString")
    Set trValueCol = tblTranslate.ListColumns("Translated Value")
    
    Dim r As Long
    For r = 1 To tblTranslate.ListRows.Count
        Dim trKey As String
        trKey = CStr(tblTranslate.DataBodyRange(r, trLookupCol.Index).Value)
        If trKey <> "" And Not dictTranslate.Exists(trKey) Then
            dictTranslate(trKey) = CStr(tblTranslate.DataBodyRange(r, trValueCol.Index).Value)
        End If
    Next r
    
    ' Now iterate Table1
    Dim i As Long
    For i = 1 To tblData.ListRows.Count
        
        ' Only process "Product detail (G)" rows
        If CStr(tblData.DataBodyRange(i, colDetailType.Index).Value) <> "Product detail (G)" Then
            GoTo NextRow
        End If
        
        Dim subtypeVal   As String
        Dim defVal       As String
        Dim chemVal      As String
        subtypeVal = CStr(tblData.DataBodyRange(i, colSubtype.Index).Value)
        defVal = CStr(tblData.DataBodyRange(i, colDefinition.Index).Value)
        chemVal = CStr(tblData.DataBodyRange(i, colBatteryChem.Index).Value)
        
        ' Build lookup key
        Dim lookupKey As String
        lookupKey = Trim(subtypeVal & defVal & chemVal)
        
        ' Translate
        Dim translatedVal As String
        If dictTranslate.Exists(lookupKey) Then
            translatedVal = dictTranslate(lookupKey)
        Else
            ' Record the error and skip aggregation
            If Not dictErrors.Exists(lookupKey) Then
                dictErrors(lookupKey) = True
            End If
            GoTo NextRow
        End If
        
        ' Aggregate based on subtype
        If subtypeVal = "WEEE" Then
            Dim weeeUnits  As Double
            Dim weeeWeight As Double
            weeeUnits = ToDouble(tblData.DataBodyRange(i, colUnits.Index).Value)
            weeeWeight = ToDouble(tblData.DataBodyRange(i, colNetWeight.Index).Value)
            
            If dictUnits.Exists(translatedVal) Then
                dictUnits(translatedVal) = dictUnits(translatedVal) + weeeUnits
                dictWeight(translatedVal) = dictWeight(translatedVal) + weeeWeight
            Else
                dictUnits(translatedVal) = weeeUnits
                dictWeight(translatedVal) = weeeWeight
            End If
        Else
            Dim batUnits  As Double
            Dim batWeight As Double
            batUnits = ToDouble(tblData.DataBodyRange(i, colNumBatteries.Index).Value)
            batWeight = ToDouble(tblData.DataBodyRange(i, colTotalMeasure.Index).Value) / 1000 'for gram to kg conversion
            
            If dictUnits.Exists(translatedVal) Then
                dictUnits(translatedVal) = dictUnits(translatedVal) + batUnits
                dictWeight(translatedVal) = dictWeight(translatedVal) + batWeight
            Else
                dictUnits(translatedVal) = batUnits
                dictWeight(translatedVal) = batWeight
            End If
        End If
        
NextRow:
    Next i
    
    ' -- 5. Write aggregated values to the output sheet ------------------------
    ' Column B holds the translated value labels; write numbers to C and D
    Dim lastOutRow As Long
    lastOutRow = outSheet.Cells(outSheet.Rows.Count, "B").End(xlUp).Row
    
    Dim outRow As Long
    For outRow = 1 To lastOutRow
        Dim cellVal As String
        cellVal = CStr(outSheet.Cells(outRow, "B").Value)
        If dictUnits.Exists(cellVal) Then
            outSheet.Cells(outRow, "C").Value = dictUnits(cellVal)
            outSheet.Cells(outRow, "D").Value = dictWeight(cellVal)
        End If
    Next outRow
    
    ' -- 6. Create error sheet with unmatched lookup keys ---------------------
    ' Remove existing error sheet if present
    Application.DisplayAlerts = False
    For Each ws In wb.Sheets
        If ws.Name = ERRORS_SHEET_NAME Then
            ws.Delete
            Exit For
        End If
    Next ws
    Application.DisplayAlerts = True
    
    If dictErrors.Count > 0 Then
        Dim errSheet As Worksheet
        Set errSheet = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        errSheet.Name = ERRORS_SHEET_NAME
        
        errSheet.Cells(1, 1).Value = "Unmatched Lookup Keys"
        errSheet.Cells(1, 1).Font.Bold = True
        
        Dim errRow As Long
        errRow = 2
        Dim errKey As Variant
        For Each errKey In dictErrors.keys
            errSheet.Cells(errRow, 1).Value = errKey
            errRow = errRow + 1
        Next errKey
        
        errSheet.Columns("A").AutoFit
        MsgBox dictErrors.Count & " lookup key(s) were not found in the translate table." & vbCrLf & _
               "See the '" & ERRORS_SHEET_NAME & "' sheet for details.", vbExclamation, "Lookup Warnings"
    Else
        MsgBox "Report completed successfully. No lookup errors.", vbInformation, "Done"
    End If

End Sub

' Add this helper function anywhere in the same module
Private Function ToDouble(v As Variant) As Double
    If IsNumeric(v) Then
        ToDouble = CDbl(v)
    Else
        ' Fallback: replace both separators explicitly using locale settings
        Dim s As String
        s = CStr(v)
        Dim decSep As String
        Dim thouSep As String
        decSep = Application.International(xlDecimalSeparator)
        thouSep = Application.International(xlThousandsSeparator)
        ' Strip thousands separator, then normalise decimal separator for CDbl
        s = Replace(s, thouSep, "")
        s = Replace(s, decSep, ".")
        If IsNumeric(s) Then
            ToDouble = CDbl(s)
        Else
            ToDouble = 0
        End If
    End If
End Function

Sub southAfricaReport(control As IRibbonControl)

    Dim workingbook As String
    Dim xlamname As String
    Dim netsuiteReportDataSheet As String
    Dim templateSheet As String
    Dim translateSheet As String
    Dim translateTable As String
    
    workingbook = ActiveWorkbook.Name
    xlamname = ThisWorkbook.Name
    netsuiteReportDataSheet = Workbooks(workingbook).Sheets(1).Name
    templateSheet = Workbooks(xlamname).Sheets("zaReportTemplate").Name
    translateSheet = Workbooks(xlamname).Sheets("zaReportTranslate").Name
    translateTable = "zaRreportTranslateTable"
    
    ' -- 1. Copy template sheet to workingbook ----------------------------------
    Dim wb As Workbook
    Dim xlam As Workbook
    Set wb = Workbooks(workingbook)
    Set xlam = Workbooks(xlamname)
    
    Const OUTPUT_SHEET_NAME As String = "ZA Report"
    Const ERRORS_SHEET_NAME As String = "ZA lookup errors"
    
    ' Remove existing output sheet if present
    Application.DisplayAlerts = False
    Dim ws As Worksheet
    For Each ws In wb.Sheets
        If ws.Name = OUTPUT_SHEET_NAME Then
            ws.Delete
            Exit For
        End If
    Next ws
    Application.DisplayAlerts = True
    
    ' Copy template as last sheet
    xlam.Sheets(templateSheet).Copy After:=wb.Sheets(wb.Sheets.Count)
    wb.Sheets(wb.Sheets.Count).Name = OUTPUT_SHEET_NAME
    
    Dim outSheet As Worksheet
    Set outSheet = wb.Sheets(OUTPUT_SHEET_NAME)
    
    ' -- 2. Reference the translate table --------------------------------------
    Dim tblTranslate As ListObject
    Set tblTranslate = xlam.Sheets(translateSheet).ListObjects(translateTable)
    
    ' -- 3. Reference Table1 in the workingbook --------------------------------
    Dim tblData As ListObject
    Set tblData = wb.Sheets(netsuiteReportDataSheet).ListObjects("Table1")
    
    ' -- 4. Loop through Table1 and aggregate ----------------------------------
    ' We use two Scripting.Dictionary objects:
    '   dictUnits  -> translatedValue => numberOfProducts (Long)
    '   dictWeight -> translatedValue => totalWeight (Double)
    Dim dictUnits  As Object
    Dim dictWeight As Object
    Set dictUnits = CreateObject("Scripting.Dictionary")
    Set dictWeight = CreateObject("Scripting.Dictionary")
    
    ' Also track lookup values that had no match
    Dim dictErrors As Object
    Set dictErrors = CreateObject("Scripting.Dictionary")
    
    ' Column references in Table1
    Dim colDetailType    As ListColumn
    Dim colSubtype       As ListColumn
    Dim colDefinition    As ListColumn
    Dim colBatteryChem   As ListColumn
    Dim colUnits         As ListColumn
    Dim colNetWeight     As ListColumn
    Dim colNumBatteries  As ListColumn
    Dim colTotalMeasure  As ListColumn
    
    Set colDetailType = tblData.ListColumns("Detail type")
    Set colSubtype = tblData.ListColumns("Subtype")
    Set colDefinition = tblData.ListColumns("Definition")
    Set colBatteryChem = tblData.ListColumns("Battery chemistry")
    Set colUnits = tblData.ListColumns("Total number of units sold (pcs)")
    Set colNetWeight = tblData.ListColumns("Sold product net weight (kg)")
    Set colNumBatteries = tblData.ListColumns("Number of batteries (pcs)")
    Set colTotalMeasure = tblData.ListColumns("Total Measure (in Measure unit)")
    
    ' Build a fast lookup dictionary from the translate table
    Dim dictTranslate As Object
    Set dictTranslate = CreateObject("Scripting.Dictionary")
    
    Dim trRow As ListRow
    Dim trLookupCol As ListColumn
    Dim trValueCol  As ListColumn
    Set trLookupCol = tblTranslate.ListColumns("LookupString")
    Set trValueCol = tblTranslate.ListColumns("Translated Value")
    
    Dim r As Long
    For r = 1 To tblTranslate.ListRows.Count
        Dim trKey As String
        trKey = Trim(CStr(tblTranslate.DataBodyRange(r, trLookupCol.Index).Value))
        If trKey <> "" And Not dictTranslate.Exists(trKey) Then
            dictTranslate(trKey) = CStr(tblTranslate.DataBodyRange(r, trValueCol.Index).Value)
        End If
    Next r
    
    ' Now iterate Table1
    Dim i As Long
    For i = 1 To tblData.ListRows.Count
        
        ' Only process "Product detail (G)" or "Item Packing" rows
        If CStr(tblData.DataBodyRange(i, colDetailType.Index).Value) <> "Product detail (G)" And CStr(tblData.DataBodyRange(i, colDetailType.Index).Value) <> "Item Packing" Then
            GoTo NextRow
        End If
        
        Dim detailVal    As String
        Dim subtypeVal   As String
        Dim defVal       As String
        Dim chemVal      As String
        detailVal = CStr(tblData.DataBodyRange(i, colDetailType.Index).Value)
        subtypeVal = CStr(tblData.DataBodyRange(i, colSubtype.Index).Value)
        defVal = CStr(tblData.DataBodyRange(i, colDefinition.Index).Value)
        chemVal = CStr(tblData.DataBodyRange(i, colBatteryChem.Index).Value)
        
        ' Build lookup key
        Dim lookupKey As String
        lookupKey = Trim(detailVal & subtypeVal & defVal & chemVal)
        
        ' Translate
        Dim translatedVal As String
        If dictTranslate.Exists(lookupKey) Then
            translatedVal = dictTranslate(lookupKey)
        Else
            ' Record the error and skip aggregation
            If Not dictErrors.Exists(lookupKey) Then
                dictErrors(lookupKey) = True
            End If
            GoTo NextRow
        End If
        
        ' Aggregate based on subtype
        If subtypeVal = "WEEE" Then
            Dim weeeWeight As Double
            Dim weeeUnits As Double
            weeeWeight = ToDouble(tblData.DataBodyRange(i, colNetWeight.Index).Value) / 1000 'for kilo to tons conversion
            weeeUnits = ToDouble(tblData.DataBodyRange(i, colUnits.Index).Value)
            If dictUnits.Exists(translatedVal) Then
                dictUnits(translatedVal) = dictUnits(translatedVal) + weeeUnits
                dictWeight(translatedVal) = dictWeight(translatedVal) + weeeWeight
            Else
                dictUnits(translatedVal) = weeeUnits
                dictWeight(translatedVal) = weeeWeight
            End If
        Else
        If detailVal = "Item Packing" Then
            Dim packWeight As Double
            Dim packUnits As Double
            packUnits = ToDouble(tblData.DataBodyRange(i, colUnits.Index).Value)
            packWeight = ToDouble(tblData.DataBodyRange(i, colTotalMeasure.Index).Value) / 1000000 'for gram to tons conversion
            If dictUnits.Exists(translatedVal) Then
                dictUnits(translatedVal) = dictUnits(translatedVal) + packUnits
                dictWeight(translatedVal) = dictWeight(translatedVal) + packWeight
            Else
                dictUnits(translatedVal) = packUnits
                dictWeight(translatedVal) = packWeight
            End If
        Else
            Dim batWeight As Double
            Dim batUnits As Double
            batUnits = ToDouble(tblData.DataBodyRange(i, colUnits.Index).Value)
            batWeight = ToDouble(tblData.DataBodyRange(i, colTotalMeasure.Index).Value) / 1000000 'for gram to tons conversion
            If dictUnits.Exists(translatedVal) Then
                dictUnits(translatedVal) = dictUnits(translatedVal) + batUnits
                dictWeight(translatedVal) = dictWeight(translatedVal) + batWeight
            Else
                dictUnits(translatedVal) = batUnits
                dictWeight(translatedVal) = batWeight
            End If
        End If
        End If
        
NextRow:
    Next i
    
    ' -- 5. Write aggregated values to the output sheet ------------------------
    ' Column A holds the translated value labels; write numbers to B
    Dim lastOutRow As Long
    lastOutRow = outSheet.Cells(outSheet.Rows.Count, "A").End(xlUp).Row
    
    Dim outRow As Long
    For outRow = 1 To lastOutRow
        Dim cellVal As String
        cellVal = CStr(outSheet.Cells(outRow, "A").Value)
        If dictUnits.Exists(cellVal) Then
            'outSheet.Cells(outRow, "C").Value = dictUnits(cellVal)
            outSheet.Cells(outRow, "B").Value = dictWeight(cellVal)
        End If
    Next outRow
    
    ' -- 6. Create error sheet with unmatched lookup keys ---------------------
    ' Remove existing error sheet if present
    Application.DisplayAlerts = False
    For Each ws In wb.Sheets
        If ws.Name = ERRORS_SHEET_NAME Then
            ws.Delete
            Exit For
        End If
    Next ws
    Application.DisplayAlerts = True
    
    If dictErrors.Count > 0 Then
        Dim errSheet As Worksheet
        Set errSheet = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        errSheet.Name = ERRORS_SHEET_NAME
        
        errSheet.Cells(1, 1).Value = "Unmatched Lookup Keys"
        errSheet.Cells(1, 1).Font.Bold = True
        
        Dim errRow As Long
        errRow = 2
        Dim errKey As Variant
        For Each errKey In dictErrors.keys
            errSheet.Cells(errRow, 1).Value = errKey
            errRow = errRow + 1
        Next errKey
        
        errSheet.Columns("A").AutoFit
        MsgBox dictErrors.Count & " lookup key(s) were not found in the translate table." & vbCrLf & _
               "See the '" & ERRORS_SHEET_NAME & "' sheet for details.", vbExclamation, "Lookup Warnings"
    Else
        MsgBox "Report completed successfully. No lookup errors.", vbInformation, "Done"
    End If

End Sub

