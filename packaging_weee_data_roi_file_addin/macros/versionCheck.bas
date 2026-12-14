Attribute VB_Name = "versionCheck"
Option Explicit

Public Const LOCAL_VERSION As String = "2.2.6"

' -- SharePoint folders -----------------------------------------------------
' The add-in's folder holds the add-in and version.txt. The excel_addins folder above it holds
' the installer for all add-ins, where the user picks this add-in by its INSTALLER_CHOICE name.
' SharePoint Online refuses plain web requests, so version.txt and the installer are read through Excel
' (which uses the user's Microsoft 365 sign-in) and the folders are opened in the browser.
' They are opened with Workbooks.Open and Format:=5 (no delimiter, one line per cell):
' Workbooks.OpenText crashes Excel on SharePoint addresses.
Private Const SP_SITE As String = "https://schoucompany-my.sharepoint.com"
Private Const SP_ADDINS_PATH As String = _
    "/personal/tamhar_schou_com/Documents/Personal/Schou-Codes-and-Files/excel_addins"
Private Const SP_FOLDER_PATH As String = SP_ADDINS_PATH & "/packaging_weee_data_roi_file_addin"
Private Const INSTALLER_FILE As String = "INSTALL_excel_addins.bat"
Private Const INSTALLER_CHOICE As String = "Packaging WEEE Data ROI"
Private Const SUPPORT_EMAIL As String = "ns.support@schou.com"

' -- Version check via SharePoint ------------------------------------------
Public Function GetLatestVersionFromSharePoint() As String
    Dim versionBook As Workbook
    Dim previousScreenUpdating As Boolean
    Dim previousDisplayAlerts As Boolean

    previousScreenUpdating = Application.ScreenUpdating
    previousDisplayAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    On Error GoTo Failed
    ' the cell's text, so a version is shown as written
    Set versionBook = Workbooks.Open(fileName:=SP_SITE & SP_FOLDER_PATH & "/version.txt", UpdateLinks:=0, _
                                     ReadOnly:=True, Format:=5, AddToMru:=False)
    GetLatestVersionFromSharePoint = CleanString(versionBook.Worksheets(1).Range("A1").Text)
    versionBook.Close SaveChanges:=False
    If GetLatestVersionFromSharePoint = "" Then GetLatestVersionFromSharePoint = "Error"

Finish:
    Application.ScreenUpdating = previousScreenUpdating
    Application.DisplayAlerts = previousDisplayAlerts
    Exit Function
Failed:
    GetLatestVersionFromSharePoint = "Error"
    Resume Finish
End Function

' -- Download the installer for all add-ins and start it --------------------
'    Falls back to opening the SharePoint folder when the download fails.
Sub downloadInstaller()
    Dim installerPath As String

    installerPath = DownloadInstallerFile()
    If installerPath = "" Then
        MsgBox "The installer could not be downloaded, so the SharePoint folder with all Excel add-ins opens in your browser." & vbCrLf & vbCrLf & _
               "1. Download " & INSTALLER_FILE & vbCrLf & _
               "2. Close all Excel windows" & vbCrLf & _
               "3. Run the downloaded installer and pick " & INSTALLER_CHOICE, vbExclamation
        Call OpenFolderInBrowser(SP_ADDINS_PATH)
        Exit Sub
    End If

    If MsgBox("The installer was saved to:" & vbCrLf & installerPath & vbCrLf & vbCrLf & _
              "Start it now? Pick " & INSTALLER_CHOICE & " in it. It asks you to close Excel, so save your work first.", _
              vbYesNo + vbQuestion) = vbYes Then
        CreateObject("Shell.Application").ShellExecute installerPath
    End If
End Sub

' Reads the installer from SharePoint through Excel (Microsoft 365 sign-in), like version.txt, and saves
' it to the Downloads folder (or the temp folder). Returns its path, or "" when it could not be downloaded.
Private Function DownloadInstallerFile() As String
    Dim installerBook As Workbook
    Dim installerLines As Variant
    Dim lastRow As Long
    Dim targetFolder As String
    Dim targetPath As String
    Dim fileNumber As Integer
    Dim i As Long
    Dim previousScreenUpdating As Boolean
    Dim previousDisplayAlerts As Boolean

    previousScreenUpdating = Application.ScreenUpdating
    previousDisplayAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    On Error GoTo Failed
    ' one line per cell, with quotes and spaces as they are
    Set installerBook = Workbooks.Open(fileName:=SP_SITE & SP_ADDINS_PATH & "/" & INSTALLER_FILE, UpdateLinks:=0, _
                                       ReadOnly:=True, Format:=5, AddToMru:=False)
    With installerBook.Worksheets(1)
        lastRow = .Cells(.Rows.Count, 1).End(xlUp).Row
        installerLines = .Range("A1:A" & lastRow).Value
    End With
    installerBook.Close SaveChanges:=False
    Set installerBook = Nothing

    ' never save something else (e.g. an error page) as a batch file
    If lastRow < 2 Then GoTo CleanUp
    If UCase$(installerLines(1, 1)) <> "@ECHO OFF" Then GoTo CleanUp

    targetFolder = Environ$("USERPROFILE") & "\Downloads"
    If Dir(targetFolder, vbDirectory) = "" Then targetFolder = Environ$("TEMP")
    targetPath = targetFolder & "\" & INSTALLER_FILE

    fileNumber = FreeFile
    Open targetPath For Output As #fileNumber
    For i = 1 To lastRow
        Print #fileNumber, CStr(installerLines(i, 1))
    Next i
    Close #fileNumber
    DownloadInstallerFile = targetPath
    GoTo Finish

Failed:
    Resume CleanUp
CleanUp:
    On Error Resume Next
    If fileNumber <> 0 Then Close #fileNumber
    If Not installerBook Is Nothing Then installerBook.Close SaveChanges:=False
    DownloadInstallerFile = ""

Finish:
    Application.ScreenUpdating = previousScreenUpdating
    Application.DisplayAlerts = previousDisplayAlerts
End Function

' -- Open the add-in's SharePoint folder in the browser --------------------
Sub OpenSharePointFolder()
    Call OpenFolderInBrowser(SP_FOLDER_PATH)
End Sub

' -- Feedback e-mail to the support mailbox --------------------------------
Sub SendFeedbackEmail(feedbackType As String, bodyTemplate As String)
    Dim subjectText As String
    subjectText = "[Packaging ROI add-in " & LOCAL_VERSION & "] " & feedbackType
    Call OpenLink("mailto:" & SUPPORT_EMAIL & "?subject=" & UrlEncode(subjectText) & _
                  "&body=" & UrlEncode(bodyTemplate))
End Sub

' -- Helpers ---------------------------------------------------------------
Public Function CleanString(ByVal s As String) As String
    Dim tmp As String
    tmp = Replace(s, vbCr, "")
    tmp = Replace(tmp, vbLf, "")
    tmp = Replace(tmp, vbTab, "")
    CleanString = Trim(tmp)
End Function

Private Sub OpenFolderInBrowser(folderPath As String)
    Call OpenLink(SP_SITE & "/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=" & _
                  Replace(folderPath, "/", "%2F"))
End Sub

' opens a web or mailto link with the default program
Private Sub OpenLink(linkAddress As String)
    On Error GoTo Failed
    Shell "rundll32.exe url.dll,FileProtocolHandler " & linkAddress, vbNormalFocus
    Exit Sub
Failed:
    MsgBox "Could not open the link:" & vbCrLf & linkAddress, vbExclamation
End Sub

Private Function UrlEncode(ByVal plainText As String) As String
    Dim i As Long
    Dim oneChar As String
    Dim charCode As Long

    For i = 1 To Len(plainText)
        oneChar = Mid$(plainText, i, 1)
        charCode = AscW(oneChar)
        If oneChar Like "[A-Za-z0-9]" Or oneChar = "-" Or oneChar = "_" Or oneChar = "." Or oneChar = "~" Then
            UrlEncode = UrlEncode & oneChar
        ElseIf charCode >= 0 And charCode < 128 Then
            UrlEncode = UrlEncode & "%" & Right$("0" & Hex(charCode), 2)
        Else
            UrlEncode = UrlEncode & oneChar
        End If
    Next i
End Function
