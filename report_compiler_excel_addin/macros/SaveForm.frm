VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} SaveForm 
   Caption         =   "Report Saving"
   ClientHeight    =   6765
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9510.001
   OleObjectBlob   =   "SaveForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "SaveForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Label1_Click()

End Sub


Private Sub txtSuffix_Change()
    Call UpdateResult
End Sub

Private Sub UserForm_Initialize()

    Dim workingbook     As String
    Dim netsuiteReportDataSheet As String
    
    workingbook = ActiveWorkbook.Name
    netsuiteReportDataSheet = Workbooks(workingbook).Sheets(1).Name
    
    ' Initialize Sold-To Country dropdown
    With cmbCountry
        .AddItem "Austria"
        .AddItem "Denmark"
        .AddItem "Finland"
        .AddItem "France"
        .AddItem "Germany"
        .AddItem "Netherlands"
        .AddItem "Poland"
        .AddItem "Sweden"
        .AddItem "Switzerland"
        ' Add more countries as needed
    End With
    cmbCountry = Workbooks(workingbook).Sheets(netsuiteReportDataSheet).Range("G2").Value
    txtYear = Year(Workbooks(workingbook).Sheets(netsuiteReportDataSheet).Range("B2").Value)
    
    ' Initialize Frequency dropdown
    With cmbFrequency
        .AddItem "Monthly"
        .AddItem "Quarterly"
        .AddItem "Bi-annual"
        .AddItem "Annual"
    End With
    
    ' Initialize Company option buttons (assuming you have labels for them)
    optCompany1.Caption = "Schou Company AS"
    optCompany2.Caption = "Schou Germany GmbH"
    optCompany3.Caption = "Schou Sverige AB"
    optCompany4.Caption = "Schou South Africa Pty Ltd"
    optCompany5.Caption = "Company E"
    optCompany6.Caption = "Company F"
    
    
    ' Initialize Reporting Types checkboxes (assuming you have labels for them)
    chkReportType1.Caption = "Packaging"
    chkReportType2.Caption = "WEEE"
    chkReportType3.Caption = "Batteries"
    chkReportType4.Caption = "CBAM"
    chkReportType5.Caption = "Report Type 5"
    chkReportType6.Caption = "Report Type 6"
    chkReportType7.Caption = "Report Type 7"
    chkReportType8.Caption = "Report Type 8"
    chkReportType9.Caption = "Report Type 9"
    chkReportType10.Caption = "Everything"
    
    
    'default save location

End Sub

Private Sub cmbFrequency_Change()
    ' Update Period dropdown based on Frequency selection
    cmbPeriod.Clear
    
    Select Case cmbFrequency.Value
        Case "Monthly"
            For i = 1 To 12
                cmbPeriod.AddItem Format(DateSerial(Year(Date), i, 1), "MM")
            Next i
        Case "Quarterly"
            cmbPeriod.AddItem "Q1"
            cmbPeriod.AddItem "Q2"
            cmbPeriod.AddItem "Q3"
            cmbPeriod.AddItem "Q4"
        Case "Bi-annual"
            cmbPeriod.AddItem "H1"
            cmbPeriod.AddItem "H2"
        Case "Annual"
            cmbPeriod.AddItem "TOT"
    End Select
End Sub

Private Sub btnBrowse_Click()
    ' Open file dialog to select a location
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    
    If fd.Show = -1 Then
        txtPath.Text = fd.SelectedItems(1) & "\"
    End If
End Sub

Private Sub btnCancel_Click()
    ' Close the form
    Unload Me
End Sub

Private Sub btnOK_Click()
    ' Save the file with txtResult.Text as the name and .xlsm extension
    Dim filePath As String
    Dim workingbook     As String
    Dim xlamname        As String

    workingbook = ActiveWorkbook.Name
    xlamname = ThisWorkbook.Name
    
    filePath = txtPath.Text & txtResult.Text & ".xlsm"
    
    ' Save the workbook
    If txtPath.Text = "" Then
        MsgBox ("No save path selected!")
        Else
        Workbooks(workingbook).SaveAs Filename:=filePath, FileFormat:=xlOpenXMLWorkbookMacroEnabled
        Unload Me
    End If
    
    ' Close the form
End Sub

Private Sub UpdateResult()
    Dim selectedCompany As String
    Dim selectedReportTypes As String
    Dim company As Variant
    Dim reportType As Variant
    
    ' Get selected company
    selectedCompany = ""
    For Each company In Array(optCompany1, optCompany2, optCompany3, optCompany4, optCompany5, optCompany6)
        If company.Value = True Then
            selectedCompany = company.Caption
            Exit For
        End If
    Next company
    
    ' Get selected report types
    selectedReportTypes = ""
    For Each reportType In Array(chkReportType1, chkReportType2, chkReportType3, chkReportType4, chkReportType5, chkReportType6, chkReportType7, chkReportType8, chkReportType9, chkReportType10)
        If reportType.Value = True Then
            If selectedReportTypes = "" Then
                selectedReportTypes = reportType.Caption
            Else
                selectedReportTypes = selectedReportTypes & "_" & reportType.Caption
            End If
        End If
    Next reportType
    
    If txtSuffix.Text = "" Then
        txtSuffix.Text = ""
    Else
        txtSuffix.Text = UCase(Replace(txtSuffix.Text, " ", "_"))
    End If
    
    ' Construct the result string
    If txtSuffix.Text = "" Then
        resultString = cmbCountry.Value & "_" & txtYear.Text & "_" & cmbPeriod.Value & "_FROM_" & selectedCompany & "_" & selectedReportTypes & "_REPORTED"
    Else
        resultString = cmbCountry.Value & "_" & txtYear.Text & "_" & cmbPeriod.Value & "_FROM_" & selectedCompany & "_" & selectedReportTypes & "_" & txtSuffix.Text & "_REPORTED"
    End If
    ' Remove spaces and convert to uppercase
    txtResult.Text = UCase(Replace(resultString, " ", ""))
End Sub

' Call UpdateResult when relevant fields change
Private Sub cmbCountry_Change()
    Call UpdateResult
End Sub

Private Sub txtYear_Change()
    Call UpdateResult
End Sub

Private Sub cmbPeriod_Change()
    Call UpdateResult
End Sub

Private Sub optCompany1_Change()
    Call UpdateResult
End Sub
Private Sub optCompany2_Change()
    Call UpdateResult
End Sub
Private Sub optCompany3_Change()
    Call UpdateResult
End Sub
Private Sub optCompany4_Change()
    Call UpdateResult
End Sub
Private Sub optCompany5_Change()
    Call UpdateResult
End Sub
Private Sub optCompany6_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType1_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType2_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType3_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType4_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType5_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType6_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType7_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType8_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType9_Change()
    Call UpdateResult
End Sub
Private Sub chkReportType10_Change()
    Call UpdateResult
End Sub


