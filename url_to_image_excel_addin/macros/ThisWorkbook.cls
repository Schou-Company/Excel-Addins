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

' =====================================================================
' DOWNLOAD METHOD (rewritten to use native "Place in Cell" pictures)
' =====================================================================
' CHANGED: This sub no longer downloads images or creates floating
' Shapes via Shapes.AddPicture. Floating shapes are only positioned
' near a cell (Left/Top coordinates) - they are never actually "in"
' the cell, which is why images drifted / didn't line up with rows.
'
' Range.InsertPictureInCell embeds the image as the cell's actual
' value (same mechanism as the =IMAGE() formula in URLPictureInsert
' below). It accepts a URL directly, so FetchImage/temp files/
' ADODB.Stream are no longer needed - Excel downloads the image for you.
'
' REQUIREMENT: InsertPictureInCell needs Excel for Microsoft 365 or
' Excel 2024+. It does not exist in Excel 2016/2019/2021.
'
' NOTE ON .Select: InsertPictureInCell has been reported to work
' reliably only on the active cell, so PlaceImageInCell selects the
' target cell before calling it. This is a deliberate exception to
' "avoid .Select" because it's a hard requirement of this specific,
' still-undocumented API - not a style choice.
Public Sub InsertImageFromURL(control As IRibbonControl)
    Const ROW_HEIGHT As Long = 165
    Const COLUMN_WIDTH As Long = 60

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim userSelection As Range
    Dim urlColumn As String
    Dim finalRow As Long
    Dim rowIndex As Long
    Dim pictureURL As String
    Dim successCount As Long
    Dim failureCount As Long

    On Error GoTo ErrorHandler

    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet

    Set userSelection = Selection
    If userSelection.Cells.Count = 1 Then
        MsgBox "Please select a full column!", vbExclamation
        Exit Sub
    End If

    urlColumn = Split(userSelection.Cells.Address(False, False), ":")(0)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    userSelection.columnWidth = COLUMN_WIDTH
    With userSelection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    finalRow = ws.Cells(ws.Rows.Count, urlColumn).End(xlUp).row

    For rowIndex = 1 To finalRow
        With ws.Range(urlColumn & rowIndex)
            If Not IsEmpty(.Value) Then
                pictureURL = FormatImageURL(.Value)
                If pictureURL <> "" Then
                    .RowHeight = ROW_HEIGHT
                    If PlaceImageInCell(ws, urlColumn, rowIndex, pictureURL) Then
                        successCount = successCount + 1
                    Else
                        failureCount = failureCount + 1
                    End If
                End If
            End If
        End With
    Next rowIndex

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ws.Range("A1").Select

    If failureCount > 0 Then
        MsgBox successCount & " image(s) inserted, " & failureCount & " failed." & vbCrLf & vbCrLf & _
               "'Insert Picture in Cell' requires Excel for Microsoft 365 or Excel 2024+, " & _
               "plus internet access to the image URLs.", vbExclamation
    End If

    Exit Sub
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "An error occurred: " & Err.Description, vbCritical
End Sub

Private Function FormatImageURL(linkValue As String) As String
    Const BASE_URL As String = "https://7046381.app.netsuite.com"
    Const MEDIA_PATH_SEGMENT As String = "/core/media/"

    If InStr(linkValue, MEDIA_PATH_SEGMENT) Then
        If Left(linkValue, Len(MEDIA_PATH_SEGMENT)) = MEDIA_PATH_SEGMENT Then
            FormatImageURL = BASE_URL & linkValue
        ElseIf InStr(linkValue, BASE_URL) = 1 Then
            FormatImageURL = linkValue
        End If
    Else
        FormatImageURL = ""
    End If
End Function

' Inserts imgURL as an in-cell picture at urlColumn & rowNum, overwriting
' whatever value (the URL text) was already there. Returns True on success.
Private Function PlaceImageInCell(ws As Worksheet, urlColumn As String, rowNum As Long, imgURL As String) As Boolean
    Dim targetCell As Range
    Set targetCell = ws.Range(urlColumn & rowNum)

    On Error Resume Next
    Err.Clear
    targetCell.Select  ' InsertPictureInCell only reliably targets the active cell
    Selection.InsertPictureInCell PictureURI:=imgURL
    PlaceImageInCell = (Err.Number = 0)
    On Error GoTo 0
End Function


' =====================================================================
' LEGACY DOWNLOAD METHOD (floating shapes - universal compatibility)
' =====================================================================
' Restored as a separate macro for customers whose Excel can't use
' InsertPictureInCell above (Excel 2016/2019/2021, older Microsoft 365
' builds on a slow update channel, or some Mac/web installs). This
' downloads each image and places it as a floating Shape sized and
' centered over the cell - it works on every Excel version, but the
' picture is not truly "in" the cell, so it can drift slightly on
' row/column resize, sort, or filter operations. This is the same
' logic as the original InsertImageFromURL, just renamed so it can
' coexist with the new in-cell version - wire it to its own ribbon
' button (onAction="InsertImageAsFloatingShape") for customers who
' need it.
Public Sub InsertImageAsFloatingShape(control As IRibbonControl)
    Const ROW_HEIGHT As Long = 165
    Const COLUMN_WIDTH As Long = 60
    Const MAX_HEIGHT As Long = 160
    Const MAX_WIDTH As Long = 180

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim userSelection As Range
    Dim urlColumn As String
    Dim finalRow As Long
    Dim rowIndex As Long
    Dim pictureURL As String

    On Error GoTo ErrorHandler

    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet

    Set userSelection = Selection
    If userSelection.Cells.Count = 1 Then
        MsgBox "Please select a full column!", vbExclamation
        Exit Sub
    End If

    urlColumn = Split(userSelection.Cells.Address(False, False), ":")(0)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    userSelection.columnWidth = COLUMN_WIDTH
    With userSelection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    finalRow = ws.Cells(ws.Rows.Count, urlColumn).End(xlUp).row

    For rowIndex = 1 To finalRow
        With ws.Range(urlColumn & rowIndex)
            If Not IsEmpty(.Value) Then
                pictureURL = FormatImageURL(.Value)
                If pictureURL <> "" Then
                    PlaceImage ws, pictureURL, urlColumn, rowIndex, MAX_HEIGHT, MAX_WIDTH
                    .ClearContents ' Clear the URL text now that the picture covers the cell
                End If
            End If
        End With
    Next rowIndex

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ws.Range("A1").Select

    Exit Sub
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "An error occurred: " & Err.Description, vbCritical
End Sub

Private Sub PlaceImage(ws As Worksheet, imgURL As String, urlColumn As String, rowNum As Long, maxHeight As Long, maxWidth As Long)
    Dim targetCell As Range
    Dim shapeObj As Shape
    Dim tempFilePath As String
    Dim aspectRatio As Double

    Set targetCell = ws.Range(urlColumn & rowNum)
    targetCell.RowHeight = maxHeight

    tempFilePath = Environ("TEMP") & "\tempImage" & rowNum & ".jpg"

    If FetchImage(imgURL, tempFilePath) Then
        On Error Resume Next
        Set shapeObj = ws.Shapes.AddPicture(fileName:=tempFilePath, _
                                             LinkToFile:=msoFalse, _
                                             SaveWithDocument:=msoCTrue, _
                                             Left:=targetCell.Left, _
                                             Top:=targetCell.Top, _
                                             Width:=-1, _
                                             Height:=-1)
        On Error GoTo 0

        If Not shapeObj Is Nothing Then
            aspectRatio = shapeObj.Width / shapeObj.Height

            If shapeObj.Height > maxHeight Then
                shapeObj.Height = maxHeight
                shapeObj.Width = maxHeight * aspectRatio
            End If

            If shapeObj.Width > maxWidth Then
                shapeObj.Width = maxWidth
                shapeObj.Height = maxWidth / aspectRatio
            End If

            shapeObj.Top = targetCell.Top + (targetCell.RowHeight - shapeObj.Height) / 2
            shapeObj.Left = targetCell.Left + (targetCell.Width - shapeObj.Width) / 2
        End If

        Kill tempFilePath
    End If
End Sub

Private Function FetchImage(pictureURL As String, savePath As String) As Boolean
    Dim httpRequest As Object
    Set httpRequest = CreateObject("MSXML2.XMLHTTP")

    On Error GoTo DownloadError
    httpRequest.Open "GET", pictureURL, False
    httpRequest.Send

    If httpRequest.Status = 200 Then
        Dim imgStream As Object
        Set imgStream = CreateObject("ADODB.Stream")
        imgStream.Type = 1 ' Binary
        imgStream.Open
        imgStream.Write httpRequest.responseBody
        imgStream.SaveToFile savePath, 2 ' Overwrite existing file
        imgStream.Close
        Set imgStream = Nothing
        FetchImage = True
    Else
        FetchImage = False
    End If

    Set httpRequest = Nothing
    Exit Function
DownloadError:
    FetchImage = False
    Set httpRequest = Nothing
End Function


' =====================================================================
' FORMULA METHOD - UNCHANGED
' =====================================================================
Public Sub URLPictureInsert(control As IRibbonControl)
'FORMULA METHOD STARTS HERE
    Const NETSUITE_URL As String = "https://7046381.app.netsuite.com"
    Const CORE_MEDIA_PATH As String = "/core/media/"
    Const DEFAULT_ROW_HEIGHT As Long = 165
    Const DEFAULT_COLUMN_WIDTH As Long = 30

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim selectedRange As Range
    Dim linkColumn As String
    Dim lastRow As Long
    Dim firstLinkCell As String
    Dim firstRow As String
    Dim i As Long
    Dim imageLink As String
    Dim file_location As String
    Dim file_to_delete As String

    On Error GoTo ErrorHandler

    Set wb = ActiveWorkbook
    Set ws = wb.ActiveSheet

    Set selectedRange = Selection
    If selectedRange.Cells.Count = 1 Then
        MsgBox "Please select a whole column!", vbExclamation
        Exit Sub
    End If

    file_location = wb.Path
    file_to_delete = file_location & "\" & wb.Name
    wb.SaveAs fileName:=file_location & "\" & wb.Name & ".xlsx", _
              FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False

    On Error Resume Next
    Kill file_to_delete
    On Error GoTo ErrorHandler

    linkColumn = Split(selectedRange.Cells.Address(False, False), ":")(0)

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    lastRow = ws.Cells(ws.Rows.Count, linkColumn).End(xlUp).row

    For i = 1 To lastRow
        With ws.Range(linkColumn & i)
            If Not IsEmpty(.Value) Then
                If ProcessImageURL(ws, .Value, i, linkColumn, firstLinkCell, firstRow) Then
                    ws.Rows(i).RowHeight = DEFAULT_ROW_HEIGHT
                End If
            End If
        End With
    Next i

    FormatSelection ws, selectedRange, firstLinkCell, firstRow, DEFAULT_COLUMN_WIDTH

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    ws.Range("A1").Select

    Exit Sub
ErrorHandler:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "An error occurred: " & Err.Description, vbCritical
End Sub

Private Function ProcessImageURL(ws As Worksheet, urlValue As String, row As Long, _
                               linkColumn As String, ByRef firstLinkCell As String, _
                               ByRef firstRow As String) As Boolean
    Const NETSUITE_URL As String = "https://7046381.app.netsuite.com"
    Const CORE_MEDIA_PATH As String = "/core/media/"

    Dim imageLink As String
    Dim imagetransformed As String

    If InStr(urlValue, CORE_MEDIA_PATH) Then
        If firstLinkCell = "" Then
            firstLinkCell = linkColumn & row
            firstRow = row & ":" & row
        End If

        If Left(urlValue, Len(CORE_MEDIA_PATH)) = CORE_MEDIA_PATH Then
            imagetransformed = "=IMAGE(""" & NETSUITE_URL & urlValue & """)"
        ElseIf InStr(urlValue, NETSUITE_URL) = 1 Then
            imagetransformed = "=IMAGE(""" & urlValue & """)"
        End If

        If imagetransformed <> "" Then
            ws.Range(linkColumn & row).Value = imagetransformed
            ProcessImageURL = True
        End If
    End If
End Function

Private Sub FormatSelection(ws As Worksheet, selectedRange As Range, _
                          firstLinkCell As String, firstRow As String, _
                          columnWidth As Long)
    Dim imageRange As Range

    selectedRange.columnWidth = columnWidth

    If firstLinkCell <> "" Then
        Set imageRange = ws.Range(firstLinkCell).Resize( _
            ws.Range(firstLinkCell).End(xlDown).row - ws.Range(firstLinkCell).row + 1)

        With imageRange
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = False
            .Orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
    End If

    If firstRow <> "" Then
        With ws.Range(firstRow).Resize( _
            ws.Range(firstRow).End(xlDown).row - ws.Range(firstRow).row + 1)
            .VerticalAlignment = xlCenter
            .WrapText = False
            .Orientation = 0
            .AddIndent = False
            .IndentLevel = 0
            .ShrinkToFit = False
            .ReadingOrder = xlContext
            .MergeCells = False
        End With
    End If
End Sub
'FORMULA METHOD ENDS HERE

' =====================================================================
' INFO - version, update check, installer, SharePoint and support links
' =====================================================================
Public Sub DisplayInfo(control As IRibbonControl)
    frmInfo.Show
End Sub
