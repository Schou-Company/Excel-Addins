Attribute VB_Name = "validationChecks"
Sub main_validation()
    Dim lo As ListObject
    Dim issues As Collection
    Dim workingBook As String, xlamName As String
    
    workingBook = ActiveWorkbook.Name
    xlamName = ThisWorkbook.Name
    
    Set lo = GetDataTable(workingBook)
    If lo Is Nothing Then Exit Sub
    
    Set issues = New Collection
    
    Call ValidateAllRows(lo, issues)
    Call CreateValidationReport(issues)
    
    MsgBox "Validation completed. " & issues.Count & " issues found. See 'Validation_Report' sheet.", vbInformation
End Sub

'--- Get the data table from active sheet
Private Function GetDataTable(workingBook As String) As ListObject
    Dim ws As Worksheet
    Dim lo As ListObject
    
    Set ws = Workbooks(workingBook).ActiveSheet
    On Error Resume Next
    Set lo = ws.ListObjects("roi_data_table")
    On Error GoTo 0
    
    If lo Is Nothing Then
        MsgBox "Error: The active sheet does not contain a table named 'roi_data_table'.", vbCritical
        Set GetDataTable = Nothing
    Else
        Set GetDataTable = lo
    End If
End Function

'--- Main validation orchestrator
Private Sub ValidateAllRows(lo As ListObject, issues As Collection)
    Dim cols As Object
    Dim dictMeasureUnits As Object, requiredDef As Object
    Dim arrDetailTypes As Variant, arrDefinitionTypes As Object
    Dim dictDetailTypes As Object, dictDuplicates As Object
    Dim dictExciseTypes As Object, dictChemistryTypes As Object
    Dim dictIECTypes As Object
    Dim dictPackagingWeights As Object, dictGWNWValues As Object
    Dim canValidatePackagingWeight As Boolean
    
    Set cols = GetTableColumns(lo, canValidatePackagingWeight)
    Set dictMeasureUnits = CreateMeasureUnitsDict()
    Set requiredDef = CreateRequiredDefDict()
    arrDetailTypes = GetDetailTypesArray()
    Set dictExciseTypes = CreateExciseTypesDict()
    Set dictChemistryTypes = CreateChemistryTypesDict()
    Set dictIECTypes = CreateIECTypesDict()
    Set arrDefinitionTypes = CreateDefinitionTypesDict()
    
    Set dictDetailTypes = CreateObject("Scripting.Dictionary")
    Set dictDuplicates = CreateObject("Scripting.Dictionary")
    Set dictPackagingWeights = CreateObject("Scripting.Dictionary")
    Set dictGWNWValues = CreateObject("Scripting.Dictionary")
    
    Call ProcessRows(lo, cols, dictMeasureUnits, requiredDef, arrDetailTypes, dictExciseTypes, dictChemistryTypes, dictIECTypes, arrDefinitionTypes, _
                     dictDetailTypes, dictDuplicates, dictPackagingWeights, dictGWNWValues, _
                     canValidatePackagingWeight, issues)
    
    If canValidatePackagingWeight Then
        Call ValidatePackagingWeights(dictPackagingWeights, dictGWNWValues, issues)
    End If
    
    Call CheckDuplicates(dictDuplicates, issues)
    Call CheckMissingDetailTypes(dictDetailTypes, issues)
End Sub

'--- Get all table columns
Private Function GetTableColumns(lo As ListObject, ByRef canValidateWeight As Boolean) As Object
    Dim cols As Object
    Dim tempCol As ListColumn
    
    Set cols = CreateObject("Scripting.Dictionary")
    
    Set cols("Item") = lo.ListColumns("Item Number")
    Set cols("ExciseType") = lo.ListColumns("Excise or WEEE")
    Set cols("Detail") = lo.ListColumns("Detail Type")
    Set cols("Subtype") = lo.ListColumns("Subtype")
    Set cols("Def") = lo.ListColumns("Definition")
    Set cols("Measure") = lo.ListColumns("Measure")
    Set cols("MeasureUnit") = lo.ListColumns("Measure unit")
    Set cols("Recycle") = lo.ListColumns("Recycled Percentage %")
    Set cols("NumBatteries") = lo.ListColumns("Number of Batteries")
    Set cols("Chemistry") = lo.ListColumns("Battery Chemistry")
    Set cols("IEC") = lo.ListColumns("IEC")
    
    ' Optional columns – safe assignment
    On Error Resume Next
    Set cols("GWNW") = lo.ListColumns("GW - NW (g)")
    If Err.Number <> 0 Then
        Set cols("GWNW") = Nothing
        Err.Clear
    End If
    
    Set cols("PcsPerMaster") = lo.ListColumns("Pieces per Master")
    If Err.Number <> 0 Then
        Set cols("PcsPerMaster") = Nothing
        Err.Clear
    End If
    
    Set cols("PcsPerInner") = lo.ListColumns("Pieces per Inner")
    If Err.Number <> 0 Then
        Set cols("PcsPerInner") = Nothing
        Err.Clear
    End If
    On Error GoTo 0

    ' Validation flag
    canValidateWeight = Not (cols("GWNW") Is Nothing _
                          Or cols("PcsPerMaster") Is Nothing _
                          Or cols("PcsPerInner") Is Nothing)
    Set GetTableColumns = cols
End Function

'--- Process all rows
Private Sub ProcessRows(lo As ListObject, cols As Object, dictMeasureUnits As Object, _
                       requiredDef As Object, arrDetailTypes As Variant, dictExciseTypes As Object, dictChemistryTypes As Object, dictIECTypes As Object, arrDefinitionTypes As Object, _
                       dictDetailTypes As Object, dictDuplicates As Object, _
                       dictPackagingWeights As Object, dictGWNWValues As Object, _
                       canValidateWeight As Boolean, issues As Collection)
    Dim r As ListRow
    Dim rowData As Object
    
    For Each r In lo.ListRows
        Set rowData = ExtractRowData(r, cols, lo.HeaderRowRange.Row, canValidateWeight)
        
        Call TrackDetailTypes(rowData, dictDetailTypes)
        Call TrackGWNWValues(rowData, dictGWNWValues, canValidateWeight)
        Call TrackPackagingWeights(rowData, dictPackagingWeights, canValidateWeight)
        Call TrackDuplicates(rowData, dictDuplicates)
        Call ValidateRow(rowData, dictMeasureUnits, requiredDef, arrDetailTypes, dictExciseTypes, dictChemistryTypes, dictIECTypes, arrDefinitionTypes, issues)
    Next r
End Sub

'--- Extract data from a single row
Private Function ExtractRowData(r As ListRow, cols As Object, headerRow As Long, canValidateWeight As Boolean) As Object
    Dim data As Object
    Set data = CreateObject("Scripting.Dictionary")
    
    data("LineNum") = r.Index + headerRow
    data("Item") = Trim(r.Range.Cells(1, cols("Item").Index).Value)
    data("ExciseType") = Trim(r.Range.Cells(1, cols("ExciseType").Index).Value)
    data("Detail") = Trim(r.Range.Cells(1, cols("Detail").Index).Value)
    data("Subtype") = Trim(r.Range.Cells(1, cols("Subtype").Index).Value)
    data("Def") = Trim(r.Range.Cells(1, cols("Def").Index).Value)
    data("Measure") = r.Range.Cells(1, cols("Measure").Index).Value
    data("MeasureUnit") = Trim(r.Range.Cells(1, cols("MeasureUnit").Index).Value)
    data("Recycle") = r.Range.Cells(1, cols("Recycle").Index).Value
    data("NumBatteries") = r.Range.Cells(1, cols("NumBatteries").Index).Value
    data("Chemistry") = r.Range.Cells(1, cols("Chemistry").Index).Value
    data("IEC") = r.Range.Cells(1, cols("IEC").Index).Value
    
    If canValidateWeight Then
        data("GWNW") = r.Range.Cells(1, cols("GWNW").Index).Value
        data("PcsPerMaster") = r.Range.Cells(1, cols("PcsPerMaster").Index).Value
        data("PcsPerInner") = r.Range.Cells(1, cols("PcsPerInner").Index).Value
    End If
    
    Set ExtractRowData = data
End Function

'--- Validate a single row
Private Sub ValidateRow(rowData As Object, dictMeasureUnits As Object, requiredDef As Object, _
                       arrDetailTypes As Variant, dictExciseTypes As Object, dictChemistryTypes As Object, dictIECTypes As Object, _
                       arrDefinitionTypes As Object, issues As Collection)
    Dim lineNum As Long, itemNum As String
    lineNum = rowData("LineNum")
    itemNum = rowData("Item")
    
    Call ValidateDetailType(rowData, arrDetailTypes, issues)
    Call ValidateSubtype(rowData, dictMeasureUnits, issues)
    Call ValidateDefinition(rowData, arrDefinitionTypes, issues)
    Call ValidateDetailRequiresSubtype(rowData, issues)
    Call ValidateNoPackaging(rowData, issues)
    Call ValidateMeasureUnit(rowData, dictMeasureUnits, issues)
    Call ValidateDefinitionRequired(rowData, requiredDef, issues)
    Call ValidateMeasureNumeric(rowData, issues)
    Call ValidateMeasureFilled(rowData, issues)
    Call ValidateMissingExciseType(rowData, issues)
    Call ValidateExciseType(rowData, dictExciseTypes, issues)
    Call ValidateItemNumber(rowData, issues)
    Call ValidateRecycledPercent(rowData, issues)
    Call ValidateBatteryFieldsRequired(rowData, issues)
    Call ValidateChemistryType(rowData, dictChemistryTypes, issues)
    Call ValidateIECType(rowData, dictIECTypes, issues)
    Call validateWeeeSize(rowData, issues)
End Sub

'--- Validation: Detail Type
Private Sub ValidateDetailType(rowData As Object, arrDetailTypes As Variant, issues As Collection)
    If rowData("Detail") <> "" And UBound(Filter(arrDetailTypes, rowData("Detail"), True)) = -1 Then
        issues.Add "Line " & rowData("LineNum") & ": Invalid detail type for item [" & rowData("Item") & _
                   "]. Detail type [" & rowData("Detail") & "] is not recognized."
    End If
End Sub

'--- Validation: Subtype
Private Sub ValidateSubtype(rowData As Object, dictMeasureUnits As Object, issues As Collection)
    If rowData("Subtype") <> "" And Not dictMeasureUnits.Exists(rowData("Subtype")) Then
        issues.Add "Line " & rowData("LineNum") & ": Invalid subtype for item [" & rowData("Item") & _
                   "]. Subtype [" & rowData("Subtype") & "] is not recognized."
    End If
End Sub

'--- Validation: Definition
Private Sub ValidateDefinition(rowData As Object, arrDefinitionTypes As Object, issues As Collection)
    If rowData("Def") <> "" And Not arrDefinitionTypes.Exists(rowData("Def")) Then
        issues.Add "Line " & rowData("LineNum") & ": Invalid definition for item [" & rowData("Item") & _
                   "]. Definition [" & rowData("Def") & "] is not recognized."
    End If
End Sub

'--- Validation: Detail Type requires Subtype
Private Sub ValidateDetailRequiresSubtype(rowData As Object, issues As Collection)
    If rowData("Detail") <> "" And rowData("Subtype") = "" Then
        issues.Add "Line " & rowData("LineNum") & ": Item [" & rowData("Item") & _
                   "] has a Detail Type filled [" & rowData("Detail") & "], but no Subtype specified."
    End If
End Sub

'--- Validation: NO PACKAGING special rules
Private Sub ValidateNoPackaging(rowData As Object, issues As Collection)
    If UCase(rowData("Subtype")) = "NO PACKAGING" Then
        If rowData("Def") <> "" Then
            issues.Add "Line " & rowData("LineNum") & ": Item [" & rowData("Item") & _
                       "] has subtype [NO PACKAGING] but definition is recorded. Must be empty."
        End If
        If rowData("Measure") <> "" And Not IsEmpty(rowData("Measure")) Then
            issues.Add "Line " & rowData("LineNum") & ": Item [" & rowData("Item") & _
                       "] has subtype [NO PACKAGING] but measure is recorded. Must be empty."
        End If
        If rowData("Recycle") <> "" And Not IsEmpty(rowData("Recycle")) Then
            issues.Add "Line " & rowData("LineNum") & ": Item [" & rowData("Item") & _
                       "] has subtype [NO PACKAGING] but recycled percentage is recorded. Must be empty."
        End If
    End If
End Sub

'--- Validation: Measure Unit
Private Sub ValidateMeasureUnit(rowData As Object, dictMeasureUnits As Object, issues As Collection)
    If UCase(rowData("Subtype")) <> "NO PACKAGING" Then
        If dictMeasureUnits.Exists(rowData("Subtype")) Then
            If LCase(rowData("MeasureUnit")) <> LCase(dictMeasureUnits(rowData("Subtype"))) Then
                issues.Add "Line " & rowData("LineNum") & ": Measure unit for item [" & rowData("Item") & _
                           "] is incorrect. For [" & rowData("Subtype") & "] subtype, the expected measure is [" & _
                           dictMeasureUnits(rowData("Subtype")) & "], recorded [" & rowData("MeasureUnit") & "] instead."
            End If
        End If
    End If
End Sub

'--- Validation: Definition Required
Private Sub ValidateDefinitionRequired(rowData As Object, requiredDef As Object, issues As Collection)
    If UCase(rowData("Subtype")) <> "NO PACKAGING" Then
        If requiredDef.Exists(rowData("Subtype")) Then
            If rowData("Def") = "" Then
                issues.Add "Line " & rowData("LineNum") & ": Missing definition for item [" & rowData("Item") & _
                           "]. Definition must be defined for [" & rowData("Subtype") & "] subtype."
            End If
        End If
        If Not requiredDef.Exists(rowData("Subtype")) Then
            If Not rowData("Def") = "" Then
                issues.Add "Line " & rowData("LineNum") & ": Definition [" & rowData("Def") & "] added for item [" & rowData("Item") & _
                           "]. Definition must be empty for [" & rowData("Subtype") & "] subtype."
            End If
        End If
        
        
    End If
End Sub

'--- Validation: Measure is numeric
Private Sub ValidateMeasureNumeric(rowData As Object, issues As Collection)
    If UCase(rowData("Subtype")) <> "NO PACKAGING" Then
        If Not IsEmpty(rowData("Measure")) Then
            If InStr(CStr(rowData("Measure")), ".") > 0 Or Not IsNumeric(rowData("Measure")) Then
                issues.Add "Line " & rowData("LineNum") & ": Measure value for item [" & rowData("Item") & _
                           "] is not a numeric value. Recorded [" & rowData("Measure") & "] in the measure value."
            End If
        End If
    End If
End Sub


'--- Validation: Measure is filled
Private Sub ValidateMeasureFilled(rowData As Object, issues As Collection)
    If UCase(rowData("Subtype")) <> "NO PACKAGING" Then
        If Not IsEmpty(rowData("Subtype")) Then
            If IsEmpty(rowData("Measure")) Then
                issues.Add "Line " & rowData("LineNum") & ": Measure value for item [" & rowData("Item") & "] is not recorded."
            End If
        End If
    End If
End Sub

'--- Validation: missing Excise Type
Private Sub ValidateMissingExciseType(rowData As Object, issues As Collection)
    If UCase(rowData("Subtype")) <> "NO PACKAGING" Then
        If IsEmpty(rowData("ExciseType")) Or rowData("ExciseType") = "" Then
            issues.Add "Line " & rowData("LineNum") & ": Excise type for [" & rowData("Item") & _
                       "] is not recorded. Value cannot be empty."
        End If
    End If
End Sub

'--- Validation: Excise Type
Private Sub ValidateExciseType(rowData As Object, dictExciseTypes As Object, issues As Collection)
    If rowData("ExciseType") <> "" And Not dictExciseTypes.Exists(rowData("ExciseType")) Then
        issues.Add "Line " & rowData("LineNum") & ": Invalid Excise type for item [" & rowData("Item") & _
                   "]. Excise type [" & rowData("ExciseType") & "] is not recognized."
    End If
End Sub

'--- Validation: Item Number
Private Sub ValidateItemNumber(rowData As Object, issues As Collection)
    If UCase(rowData("Subtype")) <> "NO PACKAGING" Then
        If rowData("Item") = "" Then
            issues.Add "Line " & rowData("LineNum") & ": Item number is not recorded. Blank rows are not allowed."
        End If
    End If
End Sub

'--- Validation: Recycled Percentage
Private Sub ValidateRecycledPercent(rowData As Object, issues As Collection)
    Dim detailType As String
    Dim Subtype As String
    detailType = UCase(Trim(rowData("Detail")))
    Subtype = UCase(rowData("Subtype"))
    
    If Subtype <> "NO PACKAGING" Then
    ' Check if Detail is one of the specified types
    If detailType = "MASTER BOX" Or detailType = "INNER BOX" Or detailType = "ITEM PACKING" Then
        ' For these types, Recycle must be filled out
        If IsEmpty(rowData("Recycle")) Or Trim(rowData("Recycle")) = "" Then
            issues.Add "Line " & rowData("LineNum") & ": Recycled percentage for item [" & rowData("Item") & _
                       "] must be filled out for Detail Type [" & rowData("Detail") & "]"
        Else
            ' Validate that it's numeric
            If Not IsNumeric(rowData("Recycle")) Then
                issues.Add "Line " & rowData("LineNum") & ": Recycled percentage for item [" & rowData("Item") & _
                           "] is not numeric! Recorded [" & rowData("Recycle") & "]"
            Else
                ' Validate that it's within proper range (0 to 1)
                If rowData("Recycle") < 0 Or rowData("Recycle") > 1 Then
                    issues.Add "Line " & rowData("LineNum") & ": Recycled percentage for item [" & rowData("Item") & _
                               "] is not a proper percentage value! Recorded [" & rowData("Recycle") & _
                               "]. Did you mean [" & rowData("Recycle") / 100 & "] ?"
                End If
            End If
        End If
        End If
    Else
        ' For all other Detail types, Recycle must be empty
        If Not IsEmpty(rowData("Recycle")) And Trim(rowData("Recycle")) <> "" Then
            issues.Add "Line " & rowData("LineNum") & ": Recycled percentage for item [" & rowData("Item") & _
                       "] must be empty for Detail Type [" & rowData("Detail") & "]. Currently recorded [" & rowData("Recycle") & "]"
        End If
    End If
End Sub

'--- Track detail types per item
Private Sub TrackDetailTypes(rowData As Object, dictDetailTypes As Object)
    Dim itemNum As String
    itemNum = rowData("Item")
    
    If Not dictDetailTypes.Exists(itemNum) Then
        Set dictDetailTypes(itemNum) = CreateObject("Scripting.Dictionary")
    End If
    If rowData("Detail") <> "" Then
        dictDetailTypes(itemNum)(rowData("Detail")) = True
    End If
End Sub

'--- Track GWNW values
Private Sub TrackGWNWValues(rowData As Object, dictGWNWValues As Object, canValidateWeight As Boolean)
    If canValidateWeight And rowData("Item") <> "" And Not IsEmpty(rowData("GWNW")) And IsNumeric(rowData("GWNW")) Then
        dictGWNWValues(rowData("Item")) = rowData("GWNW")
    End If
End Sub

'--- Track packaging weights
Private Sub TrackPackagingWeights(rowData As Object, dictPackagingWeights As Object, canValidateWeight As Boolean)
    If canValidateWeight And rowData("Item") <> "" And Not IsEmpty(rowData("Measure")) And IsNumeric(rowData("Measure")) Then
        If Not dictPackagingWeights.Exists(rowData("Item")) Then
            dictPackagingWeights(rowData("Item")) = 0
        End If
        
        Dim weightedMeasure As Double
        weightedMeasure = 0
        
        Select Case rowData("Detail")
            Case "Master Box"
                weightedMeasure = CDbl(rowData("Measure"))
            Case "Inner Box"
                weightedMeasure = CDbl(rowData("Measure"))
            Case "Item Packing"
                weightedMeasure = CDbl(rowData("Measure"))
        End Select
        
        dictPackagingWeights(rowData("Item")) = dictPackagingWeights(rowData("Item")) + weightedMeasure
    End If
End Sub

'--- Track duplicates
Private Sub TrackDuplicates(rowData As Object, dictDuplicates As Object)
    Dim uniqueKey As String
    uniqueKey = rowData("Item") & "|" & rowData("Detail") & "|" & rowData("Subtype") & "|" & rowData("Def") & "|" & rowData("MeasureUnit") & "|" & rowData("NumBatteries") & "|" & rowData("Chemistry") & "|" & rowData("IEC")
    
    If dictDuplicates.Exists(uniqueKey) Then
        dictDuplicates(uniqueKey) = dictDuplicates(uniqueKey) & "," & rowData("LineNum")
    Else
        dictDuplicates(uniqueKey) = CStr(rowData("LineNum"))
    End If
End Sub

'--- Validate packaging weights vs GWNW
Private Sub ValidatePackagingWeights(dictPackagingWeights As Object, dictGWNWValues As Object, issues As Collection)
    Dim itemKey As Variant
    For Each itemKey In dictPackagingWeights.Keys
        If dictGWNWValues.Exists(itemKey) Then
            Dim totalWeight As Double, theoreticalWeight As Double
            totalWeight = dictPackagingWeights(itemKey)
            theoreticalWeight = dictGWNWValues(itemKey)
            
            If totalWeight > theoreticalWeight Then
                issues.Add "The total packaging weight registered for item [" & itemKey & "] is [" & _
                          Format(totalWeight, "0.00") & "g] which is more than the theoretical packaging weight [" & _
                          Format(theoreticalWeight, "0.00") & "g]. Check the values or check the gross and net weight in NetSuite."
            End If
        End If
    Next itemKey
End Sub

'--- Validation: Battery fields required
Private Sub ValidateBatteryFieldsRequired(rowData As Object, issues As Collection)
    Dim Subtype As String
    Subtype = UCase(Trim(rowData("Subtype")))
    
    ' Check if Subtype is one of the battery types
    If Subtype = "BUILD IN BATTERIES" Or Subtype = "BUILD-IN BATTERIES" Or Subtype = "PORTABLE BATTERIES" Then
        ' Definition must be filled
        If IsEmpty(rowData("Def")) Or Trim(rowData("Def")) = "" Then
            issues.Add "Line " & rowData("LineNum") & ": Definition for item [" & rowData("Item") & _
                       "] must be filled out for Subtype [" & rowData("Subtype") & "]"
        End If
        
        ' Number of Batteries must be filled
        If IsEmpty(rowData("NumBatteries")) Or Trim(rowData("NumBatteries")) = "" Then
            issues.Add "Line " & rowData("LineNum") & ": Number of Batteries for item [" & rowData("Item") & _
                       "] must be filled out for Subtype [" & rowData("Subtype") & "]"
        End If
        
        ' Battery Chemistry must be filled
        If IsEmpty(rowData("Chemistry")) Or Trim(rowData("Chemistry")) = "" Then
            issues.Add "Line " & rowData("LineNum") & ": Battery Chemistry for item [" & rowData("Item") & _
                       "] must be filled out for Subtype [" & rowData("Subtype") & "]"
        End If
    Else
        ' If NOT a battery type, these fields must be empty
        If Not IsEmpty(rowData("Chemistry")) And Trim(rowData("Chemistry")) <> "" Then
            issues.Add "Line " & rowData("LineNum") & ": Battery Chemistry for item [" & rowData("Item") & _
                       "] must be empty for non-battery Subtype [" & rowData("Subtype") & "]"
        End If
        
        If Not IsEmpty(rowData("NumBatteries")) And Trim(rowData("NumBatteries")) <> "" Then
            issues.Add "Line " & rowData("LineNum") & ": Number of Batteries for item [" & rowData("Item") & _
                       "] must be empty for non-battery Subtype [" & rowData("Subtype") & "]"
        End If
        
        If Not IsEmpty(rowData("IEC")) And Trim(rowData("IEC")) <> "" Then
            issues.Add "Line " & rowData("LineNum") & ": IEC for item [" & rowData("Item") & _
                       "] must be empty for non-battery Subtype [" & rowData("Subtype") & "]"
        End If
    End If
End Sub
'--- Validation: Chemistry Type
Private Sub ValidateChemistryType(rowData As Object, CreateChemistryTypesDict As Object, issues As Collection)
    If rowData("Chemistry") <> "" And Not CreateChemistryTypesDict.Exists(rowData("Chemistry")) Then
        issues.Add "Line " & rowData("LineNum") & ": Invalid Chemistry for item [" & rowData("Item") & _
                   "]. Chemistry [" & rowData("Chemistry") & "] is not recognized."
    End If
End Sub

'--- Validation: IEC Type
Private Sub ValidateIECType(rowData As Object, CreateIECTypesDict As Object, issues As Collection)
    If rowData("IEC") <> "" And Not CreateIECTypesDict.Exists(rowData("IEC")) Then
        issues.Add "Line " & rowData("LineNum") & ": Invalid IEC code for item [" & rowData("Item") & _
                   "]. IEC [" & rowData("IEC") & "] is not recognized."
    End If
End Sub

'--- Validation: weee size
Private Sub validateWeeeSize(rowData As Object, issues As Collection)
    Dim definition As String
    definition = UCase(Trim(rowData("Def")))
    
    If definition = "4.X - LARGE EQUIPMENT" And rowData("Measure") < 50 Then
        issues.Add "Line " & rowData("LineNum") & ": Possible WEEEE subtype mismatch for item [" & rowData("Item") & _
                   "]. Definition [" & rowData("Def") & "] suggests smaller than 50 cm item. Measure registered [" & rowData("Measure") & "] cm suggests Small Equipment."
    Else
    If definition = "5.X - SMALL EQUIPMENT" And rowData("Measure") > 50 Then
        issues.Add "Line " & rowData("LineNum") & ": Possible WEEEE subtype mismatch for item [" & rowData("Item") & _
                   "]. Definition [" & rowData("Def") & "] suggests larger than 50 cm item. Measure registered [" & rowData("Measure") & "] cm suggests Large Equipment."
    End If
    End If
End Sub


'--- Check for duplicates
Private Sub CheckDuplicates(dictDuplicates As Object, issues As Collection)
    Dim dupKey As Variant, lineNumbers As String
    
    For Each dupKey In dictDuplicates.Keys
        lineNumbers = dictDuplicates(dupKey)
        If InStr(lineNumbers, ",") > 0 Then
            Dim keyParts As Variant
            keyParts = Split(dupKey, "|")
            issues.Add "Duplicate rows found on lines [" & lineNumbers & "] for Item [" & keyParts(0) & _
                      "], Detail [" & keyParts(1) & "], Subtype [" & keyParts(2) & "], Definition [" & keyParts(3) & "]"
        End If
    Next dupKey
End Sub

'--- Check for missing detail types
Private Sub CheckMissingDetailTypes(dictDetailTypes As Object, issues As Collection)
    Dim itemKey As Variant, missing As String
    
    For Each itemKey In dictDetailTypes.Keys
        missing = ""
        If Not dictDetailTypes(itemKey).Exists("Master Box") Then missing = missing & "[Master Box], "
        If Not dictDetailTypes(itemKey).Exists("Inner Box") Then missing = missing & "[Inner Box], "
        If Not dictDetailTypes(itemKey).Exists("Item Packing") Then missing = missing & "[Item Packing], "
        
        If missing <> "" And itemKey <> "" Then
            missing = Left(missing, Len(missing) - 2)
            issues.Add "Item [" & itemKey & "] is missing required detail type(s): " & missing
        End If
    Next itemKey
End Sub

'--- Create validation report
Private Sub CreateValidationReport(issues As Collection)
    Dim newSheet As Worksheet
    
    On Error Resume Next
    Application.DisplayAlerts = False
    ActiveWorkbook.Sheets("Validation_Report").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set newSheet = ActiveWorkbook.Worksheets.Add
    newSheet.Name = "Validation_Report"
    newSheet.Range("A1").Value = "Validation Issues"
    
    Dim i As Long
    For i = 1 To issues.Count
        newSheet.Cells(i + 1, 1).Value = issues(i)
    Next i
End Sub

'--- Create measure units dictionary
Private Function CreateMeasureUnitsDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "Cardboard", "g"
    dict.Add "Plastic", "g"
    dict.Add "Metal packaging", "g"
    dict.Add "Natural materials", "g"
    dict.Add "Ceramics", "g"
    dict.Add "Glass", "g"
    dict.Add "Paper", "g"
    dict.Add "Textile", "g"
    dict.Add "Silica bag", "g"
    dict.Add "Other laminates / Compound", "g"
    dict.Add "NO PACKAGING", ""
    dict.Add "WEEE", "cm"
    dict.Add "CBAM", "g"
    dict.Add "PVC Content in Item", "g"
    dict.Add "Build in Batteries", "g"
    dict.Add "Build-in Batteries", "g" 'this is to use for existing data
    dict.Add "Portable Batteries", "g"
    dict.Add "Glødelampe", "pc"
    dict.Add "Metal content", "g"
    dict.Add "Olie_Gas", "g"
    dict.Add "Olie-Gas", "g" 'this is to use for existing data
    dict.Add "Smøreolie", "ml"
    dict.Add "Sugar", "g"
    Set CreateMeasureUnitsDict = dict
End Function

'--- Create required definition dictionary
Private Function CreateRequiredDefDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.Add "Plastic", True
    dict.Add "Ceramics", True
    dict.Add "Natural materials", True
    dict.Add "Metal packaging", True
    dict.Add "Olie_Gas", True
    dict.Add "Olie-Gas", True 'this is to use for existing data
    dict.Add "Metal content", True
    dict.Add "Glødelampe", True
    dict.Add "PVC Content in Item", True
    dict.Add "WEEE", True
    dict.Add "Sugar", True
    dict.Add "Build in Batteries", True
    dict.Add "Build-in Batteries", True 'this is to use for existing data
    dict.Add "Portable Batteries", True
    dict.Add "CBAM", True
    dict.Add "RECHARGEABLE", True
    dict.Add "NON RECHARGEABLE", True
    dict.Add "NON-RECHARGEABLE", True 'this is to use for existing data
    Set CreateRequiredDefDict = dict
End Function

'--- Get Excise or WEEE types dictionary
Private Function CreateExciseTypesDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    dict.Add "WEEE Packaging Batteries", True
    dict.Add "WEEE & Packaging & Batteries (Genbrugsafgift)", True 'this is to use for existing data
    dict.Add "Excise Duty", True
    dict.Add "Excise Duty (Punktafgift)", True 'this is to use for existing data
    
    Set CreateExciseTypesDict = dict
End Function

'--- Get detail types array
Private Function GetDetailTypesArray() As Variant
    GetDetailTypesArray = Array("Master Box", "Inner Box", "Item Packing", "Product detail G", "Product detail P", "Product detail (G)", "Product detail (P)")
End Function
'--- Get chemistry types dictionary
Private Function CreateChemistryTypesDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    dict.Add "AgO -Silver - Oxide", True
    dict.Add "HgO -Mercury Oxide", True
    dict.Add "KOH - Potassium Hydroxide", True
    dict.Add "Li - Lithium", True
    dict.Add "Li-ion - Lithium-ion", True
    dict.Add "LiCoO2 - Lithium Cobalt Oxide", True
    dict.Add "LiFePO4 - Lithium Iron Phosphate", True
    dict.Add "LiFeS2 - Lithium Iron Disulfide", True
    dict.Add "LiMnO2 - Lithium Manganese Dioxide", True
    dict.Add "LiPo - Lithium-ion Polymer", True
    dict.Add "LiSOCl2 - Lithium Thionyl Chloride", True
    dict.Add "NaOH -Sodium - ion", True
    dict.Add "NiCd -Nickel - Cadmium", True
    dict.Add "NiMH - Nickel-metal Hybride", True
    dict.Add "PbHSO4 -Lead-acid", True
    dict.Add "Zn-MnO2 - Zinc-Manganese Dioxide", True
    
    Set CreateChemistryTypesDict = dict
End Function

'--- Get IEC types dictionary
Private Function CreateIECTypesDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    dict.Add "10F15", True
    dict.Add "103040", True
    dict.Add "18650", True
    dict.Add "2CR5", True
    dict.Add "2R10", True
    dict.Add "4LR44", True
    dict.Add "62133", True
    dict.Add "6F22 ", True
    dict.Add "6LR61 ", True
    dict.Add "AA", True
    dict.Add "AAA", True
    dict.Add "AG13", True
    dict.Add "B40H", True
    dict.Add "CR1220", True
    dict.Add "CR123A", True
    dict.Add "CR2016", True
    dict.Add "CR2", True
    dict.Add "CR2025", True
    dict.Add "CR2032", True
    dict.Add "CR2430", True
    dict.Add "CR2450", True
    dict.Add "HR03", True
    dict.Add "HR6", True
    dict.Add "ICE", True
    dict.Add "LR03", True
    dict.Add "LR1154", True
    dict.Add "LR14 ", True
    dict.Add "LR1130", True
    dict.Add "LR20 ", True
    dict.Add "LR44", True
    dict.Add "LR6", True
    dict.Add "R03", True
    dict.Add "R6", True

    


    Set CreateIECTypesDict = dict
End Function



'--- Create definition types dictionary
Private Function CreateDefinitionTypesDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    dict.Add "", True
    dict.Add "AUTOPÆRER - Autopærer", True
    dict.Add "EL.GLØDE - Elektriske glødelamper", True
    dict.Add "LYSSTOFRØR - Lysstofrør", True
    dict.Add "Aluminium", True
    dict.Add "Iron", True
    dict.Add "Steel", True
    dict.Add "Tin", True
    dict.Add "CO2 - CO2 Tax", True
    dict.Add "GAS - Other gas tax", True
    dict.Add "PVCCONT_00 - Fri for afgift", True
    dict.Add "PVCCONT_01_MF - Bløde rør og slanger - med ftalater", True
    dict.Add "PVCCONT_01_MFD - Bløde rør og slanger - med ftalater - dækningsafgift", True
    dict.Add "PVCCONT_01_UF - Bløde rør og slanger - uden ftalater", True
    dict.Add "PVCCONT_01_UFD - Bløde rør og slanger - uden ftalater - dækningsafgift", True
    dict.Add "PVCCONT_02_MF - Gulvbelaegningsmateriale - med ftalater", True
    dict.Add "PVCCONT_02_MFD - Gulvbelaegningsmateriale - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_02_UF - Gulvbelaegningsmateriale - uden ftalater", True
    dict.Add "PVCCONT_02_UFD - Gulvbelaegningsmateriale - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_03_MF - Andet gulveblaegningsmateriale - med ftalater", True
    dict.Add "PVCCONT_03_MFD - Andet gulveblaegningsmateriale - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_03_UF - Andet gulveblaegningsmateriale - uden ftalater", True
    dict.Add "PVCCONT_03_UFD - Andet gulveblaegningsmateriale - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_04_MF - Korkfliser - med ftalater", True
    dict.Add "PVCCONT_04_MFD - Korkfliser - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_04_UF - Korkfliser - uden ftalater", True
    dict.Add "PVCCONT_04_UFD - Korkfliser - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_05_MF - Tape bl›dgjort - med ftalater", True
    dict.Add "PVCCONT_05_MFD - Tape bl›dgjort - med ftalater", True
    dict.Add "PVCCONT_05_UF - Tape bl›dgjort - uden ftalater", True
    dict.Add "PVCCONT_05_UFD - Tape bl›dgjort - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_06_MF - Tape ikke bl›dgjort - med ftalater", True
    dict.Add "PVCCONT_06_MFD - Tape ikke bl›dgjort - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_06_UF - Tape ikke bl›dgjort - uden ftalater", True
    dict.Add "PVCCONT_06_UFD - Tape ikke bl›dgjort - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_07_MF - Tagfolier, bl›dgjorte - med ftalater", True
    dict.Add "PVCCONT_07_MFD - Tagfolier, bl›dgjorte - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_07_UF - Tagfolier, bl›dgjorte - uden ftalater", True
    dict.Add "PVCCONT_07_UFD - Tagfolier, bl›dgjorte - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_08_MF - Membranfolier, bl›dgjorte - med ftalater", True
    dict.Add "PVCCONT_08_MFD - Membranfolier, bl›dgjorte - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_08_UF - Membranfolier, bl›dgjorte - uden ftalater", True
    dict.Add "PVCCONT_08_UFD - Membranfolier, bl›dgjorte - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_09_MF - Tagplader, bl›dgjrote - med ftalater", True
    dict.Add "PVCCONT_09_MFD - Tagplader, bl›dgjrote - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_09_UF - Tagplader, bl›dgjrote - uden ftalater", True
    dict.Add "PVCCONT_09_UFD - Tagplader, bl›dgjrote - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_10_MF - Ovenlysvinduer, bl›dgjorte - med ftalater", True
    dict.Add "PVCCONT_10_MFD - Ovenlysvinduer, bl›dgjorte - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_10_UF - Ovenlysvinduer, bl›dgjorte - uden ftalater", True
    dict.Add "PVCCONT_10_UFD - Ovenlysvinduer, bl›dgjorte - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_11_MF - Chartekker og plastlommer - med ftalater", True
    dict.Add "PVCCONT_11_MFD - Chartekker og plastlommer - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_11_UF - Chartekker og plastlommer - uden ftalater", True
    dict.Add "PVCCONT_11_UFD - Chartekker og plastlommer - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_12_MF - Tidsskriftskassetter - med ftalater", True
    dict.Add "PVCCONT_12_MFD - Tidsskriftskassetter - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_12_UF - Tidsskriftskassetter - uden ftalater", True
    dict.Add "PVCCONT_12_UFD - Tidsskriftskassetter - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_13_MF - Ringbind og brevordnere - med ftalater", True
    dict.Add "PVCCONT_13_MFD - Ringbind og brevordnere - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_13_UF - Ringbind og brevordnere - uden ftalater", True
    dict.Add "PVCCONT_13_UFD - Ringbind og brevordnere - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_14_MF - Handsker - med ftalater", True
    dict.Add "PVCCONT_14_MFD - Handsker - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_14_UF - Handsker - uden ftalater", True
    dict.Add "PVCCONT_14_UFD - Handsker - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_15_MF - Forklaeder - med ftalater", True
    dict.Add "PVCCONT_15_MFD - Forklaeder - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_15_UF - Forklaeder - uden ftalater", True
    dict.Add "PVCCONT_15_UFD - Forklaeder - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_16_MF - Beskyttesesdragter - med ftalater", True
    dict.Add "PVCCONT_16_MFD - Beskyttesesdragter - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_16_UF - Beskyttesesdragter - uden ftalater", True
    dict.Add "PVCCONT_16_UFD - Beskyttesesdragter - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_17_MF - Regnt›j - med ftalater", True
    dict.Add "PVCCONT_17_MFD - Regnt›j - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_17_UF - Regnt›j - uden ftalater", True
    dict.Add "PVCCONT_17_UFD - Regnt›j - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_18_MF - Presenninger - med ftalater", True
    dict.Add "PVCCONT_18_MFD - Presenninger - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_18_UF - Presenninger - uden ftalater", True
    dict.Add "PVCCONT_18_UFD - Presenninger - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_19_MF - Daekket›j, gardiner, rollegardiner etc - med ftalater", True
    dict.Add "PVCCONT_19_MFD - Daekket›j, gardiner, rollegardiner etc - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_19_UF - Daekket›j, gardiner, rollegardiner etc - uden ftalater", True
    dict.Add "PVCCONT_19_UFD - Daekket›j, gardiner, rollegardiner etc - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_20_MF - Kabler og ledninger - med ftalater", True
    dict.Add "PVCCONT_20_MFD - Kabler og ledninger - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_20_UF - Kabler og ledninger - uden ftalater", True
    dict.Add "PVCCONT_20_UFD - Kabler og ledninger - uden ftalater - daekningsafgift", True
    dict.Add "PVCCONT_21_MF - Tagreder, st†lplader og profiler - med ftalater", True
    dict.Add "PVCCONT_21_MFD - Tagreder, st†lplader og profiler - med ftalater - daekningsafgift", True
    dict.Add "PVCCONT_21_UF - Tagreder, st†lplader og profiler - uden ftalater", True
    dict.Add "PVCCONT_21_UFD - Tagreder, st†lplader og profiler - uden ftalater - daekningsafgift", True
    dict.Add "HIGHCON - mængden af sukker >0,5g/100g", True
    dict.Add "LOWCON - mængden af sukker <0,5g/100g", True
    dict.Add "PLASTIC_01 - PET", True
    dict.Add "PLASTIC_02 - HDPE", True
    dict.Add "PLASTIC_03 - PVC", True
    dict.Add "PLASTIC_04 - LDPE", True
    dict.Add "PLASTIC_05 - PP", True
    dict.Add "PLASTIC_06 - PS", True
    dict.Add "PLASTIC_07 - OTHERS", True
    dict.Add "Wood", True
    dict.Add "Cork", True
    dict.Add "Porcelain", True
    dict.Add "1.X - Temperature exchange equipment", True
    dict.Add "2.X - Screens and monitors", True
    dict.Add "3.X - Lamps", True
    dict.Add "4.X - Large equipment", True
    dict.Add "5.X - Small equipment", True
    dict.Add "6.X - Small IT and telecom equipment", True
    dict.Add "7.X - Photovolatic panels", True
    dict.Add "NON RECHARGEABLE", True
    dict.Add "RECHARGEABLE", True
    dict.Add "Direct emission", True
    dict.Add "Indirect emission", True
    
    Set CreateDefinitionTypesDict = dict
End Function

