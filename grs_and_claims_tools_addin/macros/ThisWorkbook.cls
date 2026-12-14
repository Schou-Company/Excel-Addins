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

Sub processVendorData(control As IRibbonControl)
'
' Main macro to format data table, create vendor sheets, and save them
'
Dim sourceWorkbook As String
Dim sourceDataSheet As String
Dim xlamName As String
Dim data_range As Range
Dim tbl As ListObject
Dim uniqueVendors As Object
Dim vendor As Variant
Dim newWs As Worksheet
Dim VendorId As String
Dim sheetName As String
Dim i As Long
Dim vendorColIndex As Long
Dim destRow As Long
Dim newTableRange As Range
Dim newTbl As ListObject
Dim saveFolder As String
Dim timestamp As String
Dim ws As Worksheet
Dim newWb As Workbook

' Prompt user to continue
If MsgBox("This will create vendor sheets and save them as separate files. Continue?", vbYesNo + vbQuestion, "Confirm Process") = vbNo Then
    Exit Sub
End If

' Set up workbook references
sourceWorkbook = ActiveWorkbook.Name
xlamName = ThisWorkbook.Name
sourceDataSheet = Workbooks(sourceWorkbook).Sheets(1).Name

' ===== STEP 1: Format Data Table =====
On Error Resume Next
Sheets(sourceDataSheet).Select
Range("A1").Select
Application.CutCopyMode = False
ActiveCell.CurrentRegion.Select
Set data_range = Selection

' Add the selected range as a table
With Workbooks(sourceWorkbook).Sheets(sourceDataSheet).ListObjects.Add(xlSrcRange, data_range, , xlYes)
    .Name = "grsVendorDataTable"
End With

' Get reference to the table
On Error Resume Next
Set tbl = Workbooks(sourceWorkbook).Sheets(sourceDataSheet).ListObjects("grsVendorDataTable")
On Error GoTo 0

If tbl Is Nothing Then
    MsgBox "Failed to create table 'grsVendorDataTable'.", vbExclamation
    Exit Sub
End If

' ===== STEP 2: Create Vendor Sheets =====

' Find the "Preferred Vendor" column
vendorColIndex = 0
For i = 1 To tbl.HeaderRowRange.Columns.Count
    If tbl.HeaderRowRange.Cells(1, i).Value = "Preferred Vendor" Then
        vendorColIndex = i
        Exit For
    End If
Next i

If vendorColIndex = 0 Then
    MsgBox "Column 'Preferred Vendor' not found in table.", vbExclamation
    Exit Sub
End If

' Create dictionary to store unique vendors
Set uniqueVendors = CreateObject("Scripting.Dictionary")

' Populate unique vendors
For i = 1 To tbl.DataBodyRange.Rows.Count
    vendor = tbl.DataBodyRange.Cells(i, vendorColIndex).Value
    If Not uniqueVendors.Exists(vendor) And vendor <> "" Then
        uniqueVendors.Add vendor, vendor
    End If
Next i

' Create worksheet for each unique vendor
For Each vendor In uniqueVendors.keys
    ' Extract vendor ID and create sheet name (replace / with _)
    VendorId = Split(vendor, " ")(0)
    sheetName = Replace(VendorId, "/", "")
    
    ' Check if sheet already exists, if so delete it
    On Error Resume Next
    Set newWs = Workbooks(sourceWorkbook).Sheets(sheetName)
    On Error GoTo 0
    
    ' Create new worksheet
    Set newWs = Workbooks(sourceWorkbook).Sheets.Add(After:=Workbooks(sourceWorkbook).Sheets(Workbooks(sourceWorkbook).Sheets.Count))
    
    ' Check if sheet name already exists, if so delete the existing one
    Dim existingSheet As Worksheet
    On Error Resume Next
    Set existingSheet = Workbooks(sourceWorkbook).Sheets(sheetName)
    On Error GoTo 0
    
    If Not existingSheet Is Nothing Then
        Application.DisplayAlerts = False
        existingSheet.Delete
        Application.DisplayAlerts = True
        Set existingSheet = Nothing
    End If
    newWs.Name = sheetName
    
    ' Add vendor name in cell A1
    newWs.Range("A1").Value = vendor
    newWs.Range("A1").Font.Bold = True
    
    ' Copy headers to row 3
    tbl.HeaderRowRange.Copy newWs.Range("A3")
    
    ' Copy filtered data for this vendor
    destRow = 4
    For i = 1 To tbl.DataBodyRange.Rows.Count
        If tbl.DataBodyRange.Cells(i, vendorColIndex).Value = vendor Then
            tbl.DataBodyRange.Rows(i).Copy
            newWs.Range("A" & destRow).PasteSpecial xlPasteValues
            newWs.Range("A" & destRow).PasteSpecial xlPasteFormats
            destRow = destRow + 1
        End If
    Next i
    
    Application.CutCopyMode = False
    
    ' Format copied data as table
    If destRow > 4 Then ' Only create table if there's data
        Set newTableRange = newWs.Range("A3:A" & destRow - 1).CurrentRegion
        
        On Error Resume Next
        Set newTbl = newWs.ListObjects.Add(xlSrcRange, newTableRange, , xlYes)
        newTbl.Name = sheetName
        On Error GoTo 0
    End If
    
    ' Auto-fit columns
    newWs.Cells.Columns.AutoFit
Next vendor

' ===== STEP 3: Save Vendor Sheets =====

' Prompt user to select save location
With Application.FileDialog(msoFileDialogFolderPicker)
    .Title = "Select Folder to Save Vendor Files"
    .AllowMultiSelect = False
    If .Show = -1 Then
        saveFolder = .SelectedItems(1)
    Else
        MsgBox "Save location not selected. Files will not be saved.", vbInformation
        Exit Sub
    End If
End With

' Create timestamp
timestamp = Format(Now, "yyyymmddhhnnss")

' Save each worksheet (except the first one) as a separate workbook
Application.ScreenUpdating = False
Application.DisplayAlerts = False

For Each ws In Workbooks(sourceWorkbook).Sheets
    ' Skip the first sheet (source data sheet)
    If ws.Name <> sourceDataSheet Then
        ' Copy worksheet to new workbook
        ws.Copy
        Set newWb = ActiveWorkbook
        
        ' Save the new workbook
        Dim fileName As String
        fileName = saveFolder & "\" & ws.Name & "_" & timestamp & ".xlsx"
        newWb.SaveAs fileName, FileFormat:=xlOpenXMLWorkbook
        newWb.Close SaveChanges:=False
    End If
Next ws

Application.DisplayAlerts = True
Application.ScreenUpdating = True

' Return to source workbook
Workbooks(sourceWorkbook).Activate

MsgBox "All vendor sheets have been saved to:" & vbCrLf & saveFolder, vbInformation, "Process Complete"

End Sub


Sub formatClaimsJysk(control As IRibbonControl)
'
' "Claims: JYSK" button. The work is done in module jyskClaims.
'
RunJyskClaims
End Sub

Sub formatClaimsAction(control As IRibbonControl)
'
' "Claims: Action" button. The work is done in module actionClaims.
'
RunActionClaims
End Sub

Sub displayInfo(control As IRibbonControl)
'
' "Info" button: version, update check, installer, SharePoint and support links (form frmInfo).
'
frmInfo.Show
End Sub
