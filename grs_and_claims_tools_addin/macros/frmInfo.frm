VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmInfo 
   Caption         =   "GRS and Claims Tools – Information"
   ClientHeight    =   6195
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6450
   OleObjectBlob   =   "frmInfo.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Private Sub cmdUpdateVersion_Click()
    Call downloadInstaller
End Sub

Private Sub UserForm_Initialize()
    Dim infoMsg As String
    Dim versionInfoMsg As String
    Dim latestVersion As String
    Dim updateMsg As String

    latestVersion = GetLatestVersionFromSharePoint()

    If latestVersion = "Error" Then
        updateMsg = "Could not check for updates."
    ElseIf latestVersion <> LOCAL_VERSION Then
        updateMsg = "A newer version is available: " & latestVersion
    Else
        updateMsg = "You are using the latest version."
    End If

    versionInfoMsg = "Version: " & LOCAL_VERSION

    infoMsg = "- GRS: split the missing GRS data export into one file per vendor" & vbCrLf & _
              "- Claims: JYSK Claims Settlement Report - NetSuite vendor and item responsible, one sheet per vendor" & vbCrLf & _
              "- Claims: Action claim report - NetSuite vendor, sales price and claim quantity"

    Me.lblInfo.Caption = infoMsg
    Me.versionInfo.Caption = versionInfoMsg & vbCrLf & updateMsg
End Sub

Private Sub cmdSharePoint_Click()
    Call OpenSharePointFolder
End Sub

Private Sub cmdBugReport_Click()
    Call SendFeedbackEmail("Bug report", _
        "Describe the problem:" & vbCrLf & vbCrLf & vbCrLf & _
        "Steps to reproduce:" & vbCrLf & vbCrLf & vbCrLf & _
        "Add-in version: " & LOCAL_VERSION)
End Sub
Private Sub cmdFeatureRequest_Click()
    Call SendFeedbackEmail("Feature request", _
        "Describe the feature you would like:" & vbCrLf & vbCrLf & vbCrLf & _
        "Why is it needed:" & vbCrLf & vbCrLf & vbCrLf & _
        "Add-in version: " & LOCAL_VERSION)
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
