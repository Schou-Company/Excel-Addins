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

'Sub format_data_roi()
Sub format_data_roi(control As IRibbonControl)

' format_data_roi Macro
' formats the netsuite export into a more user-friendly data request page
'

'
Dim datasheet   As Worksheet
Dim datarange   As Range
Dim bottomMostRow As Long
Dim rightMostColumn As Long
Dim i           As Integer

Dim newSheet        As Worksheet
Dim workingBook     As String
Dim workingBookActiveSheet  As String
Dim xlamName        As String
Dim Ans         'Answer
Ans = MsgBox("Are you sure you want to transform the report data?", vbYesNo)

If Ans = vbNo Then
    End
Else
End If


workingBook = ActiveWorkbook.Name
workingBookActiveSheet = Workbooks(workingBook).ActiveSheet.Name
xlamName = ThisWorkbook.Name


'selecting range for the table insert
    Set datasheet = ActiveWorkbook.Sheets(workingBookActiveSheet)
    With datasheet
        bottomMostRow = .Cells(1, 1).End(xlDown).Row
        rightMostColumn = .Cells(1, 1).End(xlToRight).Column
        Set datarange = .Range(.Cells(1, 1), .Cells(bottomMostRow, rightMostColumn))
    End With
    
    Application.CutCopyMode = False

    datasheet.ListObjects.Add(xlSrcRange, datarange, , xlYes).Name = "roi_data_table"
    Range("roi_data_table[#All]").Select
    datasheet.ListObjects("roi_data_table").TableStyle = "TableStyleMedium1"


'formatting the table
    Range("roi_data_table[[Item Number]:[IEC]]").Select
    With Selection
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

'return to start side
    Call AddingUsefulInfo
    Range("A20").Select
    ActiveWindow.FreezePanes = True
    Range("A1").Select
    
    Call CreateDropdownTables
    Call SettingValidationRules
    
    
End Sub
Sub SettingValidationRules()

    Dim lo As ListObject
    Dim ws As Worksheet
    Dim detailCol As ListColumn, exciseCol As ListColumn, subtypeCol As ListColumn, definitionCol As ListColumn
    Dim chemistryCol As ListColumn
    Dim iecCol As ListColumn
    Dim newRow As ListRow
    Dim newRowBattery As ListRow
    Dim newSheet        As Worksheet
    Dim workingBook     As String
    Dim workingBookActiveSheet  As String
    Dim xlamName        As String
    
    workingBook = ActiveWorkbook.Name
    workingBookActiveSheet = Workbooks(workingBook).ActiveSheet.Name
    xlamName = ThisWorkbook.Name
    
    
    
    '--- Get the table
    Set ws = Workbooks(workingBook).ActiveSheet
    Set lo = ws.ListObjects("roi_data_table")
    
    '--- Find the columns dynamically by header name
    Set exciseCol = lo.ListColumns("Excise or WEEE")
    Set detailCol = lo.ListColumns("Detail Type")
    Set subtypeCol = lo.ListColumns("Subtype")
    Set definitionCol = lo.ListColumns("Definition")
    Set chemistryCol = lo.ListColumns("Battery Chemistry")
    Set iecCol = lo.ListColumns("IEC")
    
    '--- Insert a dummy row at the top
    Set newRow = lo.ListRows.Add(1)
    newRow.Range.Cells(1, exciseCol.Index).Value = "WEEE Packaging Batteries"
    newRow.Range.Cells(1, detailCol.Index).Value = "Master Box"
    newRow.Range.Cells(1, subtypeCol.Index).Value = "Plastic"
    newRow.Range.Cells(1, definitionCol.Index).Value = "PLASTIC_03 - PVC"
    
    Set newRowBattery = lo.ListRows.Add(1)
    newRowBattery.Range.Cells(1, exciseCol.Index).Value = "WEEE Packaging Batteries"
    newRowBattery.Range.Cells(1, detailCol.Index).Value = "Product detail G"
    newRowBattery.Range.Cells(1, subtypeCol.Index).Value = "Build in Batteries"
    newRowBattery.Range.Cells(1, definitionCol.Index).Value = "NON RECHARGEABLE"
    newRowBattery.Range.Cells(1, chemistryCol.Index).Value = "Li - Lithium"
    newRowBattery.Range.Cells(1, iecCol.Index).Value = "AAA"
    
    '--- Apply validation for ExciseColumn
    With exciseCol.DataBodyRange.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Formula1:="WEEE Packaging Batteries, Excise Duty"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .ShowError = True
    End With
    
    '--- Apply validation for Detail Type (Depends on Excise or WEEE column)
    With detailCol.DataBodyRange.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Formula1:="=INDIRECT(SUBSTITUTE(" & _
                        exciseCol.DataBodyRange.Cells(1, 1).Address(False, False) & _
                        ","" "",""_""))"
        .InCellDropdown = True
    End With
    
    '--- Apply validation for Subtype (depends on Detail Type column)
    With subtypeCol.DataBodyRange.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Formula1:="=INDIRECT(SUBSTITUTE(" & _
                        detailCol.DataBodyRange.Cells(1, 1).Address(False, False) & _
                        ","" "",""_""))"
        .InCellDropdown = True
    End With
    
    '--- Apply validation for Definition (depends on Subtype column)
    With definitionCol.DataBodyRange.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Formula1:="=INDIRECT(SUBSTITUTE(" & _
                        subtypeCol.DataBodyRange.Cells(1, 1).Address(False, False) & _
                        ","" "",""_""))"
        .InCellDropdown = True
    End With
    
    '--- Apply validation for Battery chemistry (depends on Definition column)
    With chemistryCol.DataBodyRange.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Formula1:="=INDIRECT(SUBSTITUTE(" & _
                        definitionCol.DataBodyRange.Cells(1, 1).Address(False, False) & _
                        ","" "",""_""))"
        .InCellDropdown = True
    End With
    
    '--- Apply validation for IEC (depends on Subtype column)
    With iecCol.DataBodyRange.Validation
        .Delete
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertWarning, _
             Formula1:="=INDIRECT(SUBSTITUTE(" & subtypeCol.DataBodyRange.Cells(1, 1).Address(False, False) & ","" "",""_"") & ""_IEC"")"
        .InCellDropdown = True
    End With
    
    '--- Remove dummy row
    newRow.Delete
    newRowBattery.Delete
    
End Sub
Sub CreateDropdownTables()

    Dim workingBook     As Workbook
    Dim workingBookActiveSheet  As String
    Dim xlamName        As String
    Dim copiedSheet     As Worksheet
    
    Set workingBook = ActiveWorkbook
    workingBookActiveSheet = workingBook.ActiveSheet.Name
    xlamName = ThisWorkbook.Name
    
    ' Copy the dropdown_tables sheet from xlam to working workbook
    ThisWorkbook.Sheets("dropdown_tables").Copy After:=workingBook.Sheets(workingBook.Sheets.Count)
    
    ' Reference the newly copied sheet and hide it
    Set copiedSheet = workingBook.Sheets(workingBook.Sheets.Count)
    copiedSheet.Visible = xlSheetHidden
    
End Sub
Sub AddingUsefulInfo()
    ' Adding guiding lines and useful information

    ' Set up header
    
    Dim selectionRange As Range
    Dim startColumn As Long
   
    ' Define guidance text
    Dim guidance As Variant
        guidance = Array( _
            Array("Column ""Item Number""", "1. Product number is Schou's product number"), _
            Array("Column ""Item Description""", "2. Write description of the product"), _
            Array("Column ""Detail Type""", "3. Select the detail you want to describe"), _
            Array("Column ""Subtype""", "4. Select the type of product detail"), _
            Array("Column ""Definition""", "5. Select the type of plastic or metal or natural material packaging, if ""Plastic"", ""Metal packaging"" or ""Natural materials"" is selected in the ""Subtype"" column"), _
            Array("Column ""Measure""", "6. Write in the weight in grams of one described detail"), _
            Array("Column ""Measure unit""", "7. Is always ""g"" for packaging details"), _
            Array("Column ""Recycled Percentage %""", ""), _
            Array("extra", "Add multiple lines for each product to list all packaging details!"), _
            Array("extra", "Master and inner packaging weight has to relate to 1 piece of product! (if the total weight of the master box is 1000g, and has 10 sales product ion, then the registered weight is 100g!)"), _
            Array("extra", "if a product has no inner box of master or item, you still need to select ""Inner box"" or ""Master box"" or ""Item packing"" in column ""Detail Type"" and then in the column ""Subtype"" set it to ""NO PACKAGING""") _
        )
   
   'inserting whitespace lines
    Dim j As Integer
    Rows("1:1").Select
    For j = 1 To UBound(guidance) + 8
        Selection.Insert Shift:=xlDown
    Next j
   
    startColumn = Range("roi_data_table[[#Headers],[Item Number]]").Column
    Set selectionRange = Range(Cells(2, startColumn), Cells(2, startColumn + 13))
    
    With selectionRange
        .Merge
        .Value = "QUICK GUIDE"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .Font.Bold = True
        .Font.Size = 14
        .Font.ThemeColor = xlThemeColorDark1
        .Interior.ThemeColor = xlThemeColorLight1
        .Interior.Pattern = xlSolid
    End With

    ' Set up sub-header
    Set selectionRange = Range(Cells(3, startColumn), Cells(3, startColumn + 13))
    With selectionRange
        .Merge
        .Value = "'--> READ BEFORE USE AND SEE EXAMPLE FOR UNDERSTANDING <--"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .Font.Bold = True
        .Font.Size = 14
        .Font.ThemeColor = xlThemeColorDark1
        .Interior.ThemeColor = xlThemeColorLight1
        .Interior.Pattern = xlSolid
    End With

    Dim i As Integer
    For i = 0 To UBound(guidance)
        Cells(i + 5, startColumn).Value = guidance(i)(0)
        Cells(i + 5, startColumn + 1).Value = guidance(i)(1)
    Next i

    ' Apply border to the guidance area
    Dim formatRange As Range
    Set formatRange = Range(Cells(5, startColumn), Cells(5 + UBound(guidance), startColumn + 13))
    formatRange.Borders(xlDiagonalDown).LineStyle = xlNone
    formatRange.Borders(xlDiagonalUp).LineStyle = xlNone
    With formatRange.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With formatRange.Borders(xlEdgeTop)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With formatRange.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With
    With formatRange.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlMedium
    End With

    ' Highlight extra notes
    Set selectionRange = Range(Cells(13, startColumn), Cells(5 + UBound(guidance), startColumn + 13))
    With selectionRange
        .Interior.Color = 65535
        .Font.Bold = True
        .Font.Color = -16776961
        .Font.Italic = True
    End With

    Range("roi_data_table[[#Headers],[Item Number]]").Select

End Sub

Sub format_jysk_data(control As IRibbonControl)

    ' call the JYSK packaging data formatting in the jyskFormatting module
    Call format_jysk_data_main

End Sub

Sub data_validation(control As IRibbonControl)

    ' call the data validation functions in the validationChecks module
    Call main_validation
    

End Sub

'Sub createcsv()
Sub createcsv(control As IRibbonControl)


    Dim datasheet               As Worksheet
    Dim workingBook             As String
    Dim workingBookActiveSheet  As String
    Dim xlamName                As String
    Dim xlamWorkbook            As Workbook
    Dim idReferencesSheet       As Worksheet
    Dim csvSheet                As Worksheet
    Dim roiTable                As ListObject
    Dim csvTable                As ListObject
    Dim i                       As Long
    Dim lastRow                 As Long
    Dim folderPath              As String
    Dim fileName                As String
    Dim fileNum                 As Integer
    Dim csvContent              As String
    Dim j                       As Long
    
    ' Initialize variables
    xlamName = ThisWorkbook.Name
    Set idReferencesSheet = ThisWorkbook.Sheets("ExciseIDTables")
    workingBook = ActiveWorkbook.Name
    workingBookActiveSheet = Workbooks(workingBook).ActiveSheet.Name
    Set datasheet = Workbooks(workingBook).Sheets(workingBookActiveSheet)
    
    ' Create new worksheet for CSV data
    On Error Resume Next
    Application.DisplayAlerts = False
    Workbooks(workingBook).Sheets("CSV upload data").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set csvSheet = Workbooks(workingBook).Sheets.Add
    csvSheet.Name = "CSV upload data"
    
    ' Create headers for the new table
    With csvSheet
        .Cells(1, 1).Value = "item_number"
        .Cells(1, 2).Value = "excise_or_weee"
        .Cells(1, 3).Value = "type_1"
        .Cells(1, 4).Value = "type_2"
        .Cells(1, 5).Value = "type_3"
        .Cells(1, 6).Value = "chemistry"
        .Cells(1, 7).Value = "excise_or_weee_id"
        .Cells(1, 8).Value = "type_1_id"
        .Cells(1, 9).Value = "type_2_id"
        .Cells(1, 10).Value = "type_3_id"
        .Cells(1, 11).Value = "chemistry_id"
        .Cells(1, 12).Value = "excise_id"
        .Cells(1, 13).Value = "measure"
        .Cells(1, 14).Value = "measure_unit"
        .Cells(1, 15).Value = "recycled_percentage"
        .Cells(1, 16).Value = "number_of_batteries"
        .Cells(1, 17).Value = "battery_brand"
        .Cells(1, 18).Value = "iec"
    End With
    
    ' Get the roi_data_table from the active sheet
    Set roiTable = datasheet.ListObjects("roi_data_table")
    
    ' Process each row in the roi_data_table
    For i = 1 To roiTable.DataBodyRange.Rows.Count
        With csvSheet
            ' Add Item Number
            .Cells(i + 1, 1).Value = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Item Number").Index).Value
            
            ' Process Excise or WEEE
            Dim exciseValue As String
            Dim exciseID As String
            exciseValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Excise or WEEE").Index).Value
            exciseValue = GetNetsuiteNameTable(idReferencesSheet, "ExciseOrWEEE", exciseValue)
            exciseID = GetIDFromTable(idReferencesSheet, "ExciseOrWEEE", exciseValue)
            .Cells(i + 1, 2).Value = exciseValue
            .Cells(i + 1, 7).Value = exciseID
            
            ' Process Detail Type -> Type1
            Dim type1Value As String
            Dim type1ID As String
            type1Value = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Detail Type").Index).Value
            type1Value = GetNetsuiteNameTable(idReferencesSheet, "Type1", type1Value)
            type1ID = GetIDFromTable(idReferencesSheet, "Type1", type1Value)
            .Cells(i + 1, 3).Value = type1Value
            .Cells(i + 1, 8).Value = type1ID
            
            ' Process Subtype -> Type2
            Dim type2Value As String
            Dim type2ID As String
            type2Value = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Subtype").Index).Value
            type2Value = GetNetsuiteNameTable(idReferencesSheet, "Type2", type2Value)
            type2ID = GetIDFromTable(idReferencesSheet, "Type2", type2Value)
            .Cells(i + 1, 4).Value = type2Value
            .Cells(i + 1, 9).Value = type2ID
            
            ' Process Definition -> Type3
            Dim type3Value As String
            Dim type3ID As String
            type3Value = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Definition").Index).Value
            type3Value = GetNetsuiteNameTable(idReferencesSheet, "Type3", type3Value)
            type3ID = GetIDFromTable(idReferencesSheet, "Type3", type3Value)
            .Cells(i + 1, 5).Value = type3Value
            .Cells(i + 1, 10).Value = type3ID
            
            ' Process Battery Chemistry -> Chemistry
            Dim chemValue As String
            Dim chemID As String
            chemValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Battery Chemistry").Index).Value
            chemValue = GetNetsuiteNameTable(idReferencesSheet, "Chemistry", chemValue)
            chemID = GetIDFromTable(idReferencesSheet, "Chemistry", chemValue)
            .Cells(i + 1, 6).Value = chemValue
            .Cells(i + 1, 11).Value = chemID
            
            ' Create excise_id by concatenating all IDs with underscores
            .Cells(i + 1, 12).Value = exciseID & "_" & type1ID & "_" & type2ID & "_" & type3ID & "_" & chemID
            
            ' Adding the data values: measure
            ' kept as a number: a text such as 29,1562 written back to a cell is read as 291562
            Dim measureValue As Variant
            measureValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Measure").Index).Value
            .Cells(i + 1, 13).Value = measureValue
            
            ' Adding the data values: measure unit
            Dim measureUnitValue As String
            measureUnitValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Measure Unit").Index).Value
            .Cells(i + 1, 14).Value = measureUnitValue
            
            ' Adding the data values: recycled percent
            Dim recycledPercentValue As String
            recycledPercentValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Recycled Percentage %").Index).Value
            If recycledPercentValue = "" Then
                .Cells(i + 1, 15).Value = recycledPercentValue
            Else
                .Cells(i + 1, 15).Value = recycledPercentValue * 100
            End If
        
            ' Adding the data values: number of batteries
            Dim numberOfBatteriesValue As String
            numberOfBatteriesValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Number of Batteries").Index).Value
            .Cells(i + 1, 16).Value = numberOfBatteriesValue
        
            ' Adding the data values: battery brand
            Dim batteryBrandValue As String
            batteryBrandValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("Battery Brand").Index).Value
            .Cells(i + 1, 17).Value = batteryBrandValue
        
            ' Adding the data values: battery IEC
            Dim iecValue As String
            iecValue = roiTable.DataBodyRange.Cells(i, roiTable.ListColumns("IEC").Index).Value
            .Cells(i + 1, 18).Value = iecValue
                    
        End With
    Next i
    
    ' Prompt user for folder selection
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Select folder to save CSV file"
    
    If fd.Show = -1 Then
        folderPath = fd.SelectedItems(1)
        fileName = folderPath & "\item_packaging_weee_data_" & LOCAL_VERSION & "_" & Format(Now, "yyyy-mm-dd_hh-mm-ss") & ".csv"
        
        ' Build CSV content with semicolon separation
        csvContent = ""
        lastRow = csvSheet.Cells(csvSheet.Rows.Count, 1).End(xlUp).Row
        
        For i = 1 To lastRow
            For j = 1 To 18
                csvContent = csvContent & csvSheet.Cells(i, j).Value
                If j < 18 Then csvContent = csvContent & ";"
            Next j
            csvContent = csvContent & vbCrLf
        Next i
        
        ' Save CSV file
        fileNum = FreeFile
        Open fileName For Output As #fileNum
        Print #fileNum, csvContent
        Close #fileNum
        
        MsgBox "CSV file saved successfully to: " & fileName
        Dim webURL As String
        webURL = "https://7046381.app.netsuite.com/app/setup/assistants/nsimport/importassistant.nl?recid=379&new=T"
        On Error Resume Next
        Shell "rundll32.exe url.dll,FileProtocolHandler " & webURL, vbNormalFocus
        'Workbooks("workingBook").FollowHyperlink (webURL)
    Else
        MsgBox "Operation cancelled by user."
    End If
    
    Set csvSheet = Nothing
    Set roiTable = Nothing
    Set idReferencesSheet = Nothing
End Sub

' Helper function to lookup ID from reference tables
Function GetIDFromTable(ws As Worksheet, tableName As String, lookupValue As String) As String
    Dim tbl As ListObject
    Dim i As Long
    Dim foundMatch As Boolean
    
    On Error Resume Next
    Set tbl = ws.ListObjects(tableName)
    On Error GoTo 0
    
    If Not tbl Is Nothing Then
        ' First try to match with TranslatedName
        For i = 1 To tbl.DataBodyRange.Rows.Count
            If tbl.DataBodyRange.Cells(i, tbl.ListColumns("TranslatedName").Index).Value = lookupValue Then
                GetIDFromTable = tbl.DataBodyRange.Cells(i, tbl.ListColumns("Internal ID").Index).Value
                foundMatch = True
                Exit Function
            End If
        Next i
        
        ' If not found, try Name column
        If Not foundMatch Then
            For i = 1 To tbl.DataBodyRange.Rows.Count
                If tbl.DataBodyRange.Cells(i, tbl.ListColumns("Name").Index).Value = lookupValue Then
                    GetIDFromTable = tbl.DataBodyRange.Cells(i, tbl.ListColumns("Internal ID").Index).Value
                    Exit Function
                End If
            Next i
        End If
    End If
    
    ' Return empty string if not found
    GetIDFromTable = ""
End Function
' Helper function to lookup ID from reference tables
Function GetNetsuiteNameTable(ws As Worksheet, tableName As String, lookupValue As String) As String
    Dim tbl As ListObject
    Dim i As Long
    Dim foundMatch As Boolean
    
    On Error Resume Next
    Set tbl = ws.ListObjects(tableName)
    On Error GoTo 0
    
    If Not tbl Is Nothing Then
        ' First try to match with TranslatedName
        For i = 1 To tbl.DataBodyRange.Rows.Count
            If tbl.DataBodyRange.Cells(i, tbl.ListColumns("TranslatedName").Index).Value = lookupValue Then
                GetNetsuiteNameTable = tbl.DataBodyRange.Cells(i, tbl.ListColumns("Name").Index).Value
                foundMatch = True
                Exit Function
            End If
        Next i
        
        ' If not found, try Name column
        If Not foundMatch Then
            For i = 1 To tbl.DataBodyRange.Rows.Count
                If tbl.DataBodyRange.Cells(i, tbl.ListColumns("Name").Index).Value = lookupValue Then
                    GetNetsuiteNameTable = tbl.DataBodyRange.Cells(i, tbl.ListColumns("Name").Index).Value
                    Exit Function
                End If
            Next i
        End If
    End If
    
    ' Return empty string if not found
    GetNetsuiteNameTable = ""
End Function



Sub display_info(control As IRibbonControl)
    frmInfo.Show
End Sub

