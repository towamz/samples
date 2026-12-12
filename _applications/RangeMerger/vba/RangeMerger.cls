Option Explicit

Private Type TRangeMerger
    TargetFolderPath As String
    FilePattern As String
    TargetFilePathsCollection As Collection
    SourceSheetName As String
    CopyRangeAddress As String
    WbMergePath As String
    MergeSheetName As String
    AddWbName As Boolean

    WbMerge As Workbook
    WsMerge As Worksheet
    SourceRange As Range
End Type

Private Enum ERangeMergerError
    FolderNotFound = vbObjectError + 1090
    NoFiles = vbObjectError + 1091
    MergeBookUnavailable = vbObjectError + 1092
    InvalidParams = vbObjectError + 1099
End Enum

Private this As TRangeMerger
Private FSO As Object

Public Property Let TargetFolderPath(ByVal folderString As String)
    If folderString = "" Then
        this.TargetFolderPath = ""
        Exit Property
    End If

    If FSO.GetDriveName(folderString) = "" Then
        folderString = FSO.BuildPath(ThisWorkbook.Path, folderString)
    End If
    folderString = FSO.GetAbsolutePathName(folderString)

    If Not FSO.FolderExists(folderString) Then
        RaiseError ERangeMergerError.FolderNotFound, folderString
    End If

    this.TargetFolderPath = folderString
End Property

Public Property Let FilePattern(ByVal patternString As String)
    this.FilePattern = patternString
End Property

Public Property Set TargetFilePathsCollection(ByVal filePaths As Collection)
    Set this.TargetFilePathsCollection = filePaths
End Property

Public Property Let SourceSheetName(ByVal sheetName As String)
    this.SourceSheetName = sheetName
End Property

Public Property Let CopyRangeAddress(ByVal rangeAddress As String)
    this.CopyRangeAddress = rangeAddress
End Property

Public Property Let WbMergePath(ByVal workbookString As String)
    If workbookString = "" Then
        this.WbMergePath = ""
        Exit Property
    End If

    If FSO.GetDriveName(workbookString) = "" Then
        workbookString = FSO.BuildPath(ThisWorkbook.Path, workbookString)
    End If

    this.WbMergePath = FSO.GetAbsolutePathName(workbookString)
End Property

Public Property Let MergeSheetName(ByVal sheetName As String)
    this.MergeSheetName = sheetName
End Property

Public Property Let AddWbName(ByVal addName As Boolean)
    this.AddWbName = addName
End Property

Private Sub Class_Initialize()
    Set FSO = CreateObject("Scripting.FileSystemObject")

    this.FilePattern = "*.xlsx"
    this.AddWbName = False
End Sub

Private Sub Class_Terminate()
    Set FSO = Nothing
    Set this.TargetFilePathsCollection = Nothing
    Set this.WbMerge = Nothing
    Set this.WsMerge = Nothing
    Set this.SourceRange = Nothing
End Sub

Public Sub PrintSettings()
    Debug.Print "TargetFolderPath:" & vbTab & this.TargetFolderPath
    Debug.Print "FilePattern:" & vbTab & this.FilePattern

    If this.TargetFilePathsCollection Is Nothing Then
        Debug.Print "TargetFilePathsCollection:" & vbTab & "(指定なし)"
    Else
        Debug.Print "TargetFilePathsCollection:" & vbTab & this.TargetFilePathsCollection.Count & "件"
    End If

    Debug.Print "SourceSheetName:" & vbTab & this.SourceSheetName
    Debug.Print "CopyRangeAddress:" & vbTab & this.CopyRangeAddress
    Debug.Print "WbMergePath:" & vbTab & IIf(this.WbMergePath = "", "(指定なし: このブック)", this.WbMergePath)
    Debug.Print "MergeSheetName:" & vbTab & this.MergeSheetName
    Debug.Print "AddWbName:" & vbTab & this.AddWbName
End Sub

Public Sub MergeRanges()
    Dim filePaths As Collection
    Dim failedPaths As Collection
    Dim failedPath As Variant
    Dim copyCount As Long
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    Debug.Print "プログラム開始時間:" & Format(Now(), "yyyymmdd-hhmmss")

    Call ValidateSettings

    If this.TargetFilePathsCollection Is Nothing Then
        Set filePaths = CollectFilePaths()
    Else
        Set filePaths = this.TargetFilePathsCollection
    End If

    If filePaths.Count = 0 Then
        RaiseError ERangeMergerError.NoFiles
    End If

    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Call PrepareMergeBook

    Set failedPaths = CopyRanges(filePaths, copyCount)

    If copyCount = 0 Then
        this.WsMerge.Range("A1").Value = "マージ対象のデータがありませんでした"
    End If

    this.WbMerge.Save

Cleanup:
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    On Error GoTo 0

    Call RestoreApplication

    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If

    If failedPaths Is Nothing Then Set failedPaths = New Collection

    If failedPaths.Count <> 0 Then
        Debug.Print "'貼り付けに失敗したファイル"
        For Each failedPath In failedPaths
            Debug.Print "paths.Add """ & failedPath & """"
        Next
    End If

    If this.WbMergePath = "" Then
        Debug.Print "マージ先ブック:" & ThisWorkbook.Name
    Else
        Debug.Print "マージ先ブック:" & this.WbMergePath
    End If
    Debug.Print "マージ先シート:" & this.MergeSheetName
    Debug.Print "貼り付けたブック数:" & copyCount
    Debug.Print "プログラム終了時間:" & Format(Now(), "yyyymmdd-hhmmss")
End Sub

Private Sub PrepareMergeBook()
    Dim mergePath As String
    Dim wbOpened As Workbook
    Dim wbNew As Workbook
    Dim errNum As Long
    Dim errDesc As String

    Set this.WbMerge = Nothing
    Set this.WsMerge = Nothing
    mergePath = this.WbMergePath

    If mergePath = "" Then
        Set this.WbMerge = ThisWorkbook
    Else
        Set wbOpened = GetOpenBook(mergePath)

        If Not wbOpened Is Nothing Then
            If StrComp(wbOpened.FullName, mergePath, vbTextCompare) <> 0 Then
                RaiseError ERangeMergerError.MergeBookUnavailable, "同名の別のブックが開いています: " & wbOpened.FullName
            End If
            Set this.WbMerge = wbOpened
        ElseIf FSO.FileExists(mergePath) Then
            Set this.WbMerge = OpenBook(mergePath, False)
            If this.WbMerge Is Nothing Then
                RaiseError ERangeMergerError.MergeBookUnavailable, mergePath
            End If
        Else
            Set wbNew = Workbooks.Add(xlWBATWorksheet)

            On Error Resume Next
            wbNew.SaveAs fileName:=mergePath, FileFormat:=FileFormatOf(mergePath)
            errNum = Err.Number
            errDesc = Err.Description
            On Error GoTo 0

            If errNum <> 0 Then
                wbNew.Close SaveChanges:=False
                RaiseError ERangeMergerError.MergeBookUnavailable, mergePath & "," & errDesc
            End If

            Set this.WbMerge = wbNew
        End If
    End If

    If this.WbMerge.ReadOnly Then
        RaiseError ERangeMergerError.MergeBookUnavailable, "読み取り専用で開かれています: " & this.WbMerge.FullName
    End If

    If Not GetSheet(this.WbMerge, this.MergeSheetName) Is Nothing Then
        RaiseError ERangeMergerError.InvalidParams, "マージ用シートがすでに存在します: " & this.MergeSheetName
    End If

    On Error Resume Next
    Set this.WsMerge = this.WbMerge.Worksheets.Add(After:=this.WbMerge.Worksheets(this.WbMerge.Worksheets.Count))
    If Err.Number <> 0 Then
        RaiseError ERangeMergerError.MergeBookUnavailable, Err.Description
    End If
    On Error GoTo 0

    this.WsMerge.Name = this.MergeSheetName
End Sub

Private Function CopyRanges(ByVal filePaths As Collection, ByRef copyCount As Long) As Collection
    Dim failedPaths As New Collection
    Dim filePath As Variant
    Dim wbData As Workbook
    Dim wsData As Worksheet
    Dim srcRange As Range
    Dim dstRange As Range
    Dim destinationRow As Long
    Dim rangeRows As Long
    Dim rangeColumns As Long
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    destinationRow = 1

    On Error GoTo Cleanup

    For Each filePath In filePaths
        If Left(FSO.GetFileName(CStr(filePath)), 2) = "~$" Then
            Debug.Print "Excel一時ファイルは対象外:" & filePath
        ElseIf Not GetOpenBook(filePath) Is Nothing Then
            Debug.Print "すでに開いているファイル名:" & filePath
            failedPaths.Add filePath
        Else
            Set wbData = OpenBook(filePath)

            If wbData Is Nothing Then
                failedPaths.Add filePath
            Else
                Set wsData = GetSheet(wbData, this.SourceSheetName)

                If wsData Is Nothing Then
                    Debug.Print "対象シートなしファイル名:" & filePath
                Else
                    On Error Resume Next
                    Set srcRange = wsData.Range(this.CopyRangeAddress)
                    errNum = Err.Number
                    errDesc = Err.Description
                    On Error GoTo Cleanup

                    If errNum <> 0 Then
                        failedPaths.Add filePath
                        Debug.Print "貼り付け範囲を取得できませんでした:" & filePath & "," & errDesc
                    ElseIf srcRange.Areas.Count <> 1 Or srcRange.Rows.Count = wsData.Rows.Count Or srcRange.Columns.Count = wsData.Columns.Count Then
                        failedPaths.Add filePath
                        Debug.Print "貼り付け範囲が連続した矩形ではありません:" & filePath
                    Else
                        rangeRows = srcRange.Rows.Count
                        rangeColumns = srcRange.Columns.Count
                        Set dstRange = this.WsMerge.Cells(destinationRow, srcRange.Column).Resize(rangeRows, rangeColumns)

                        dstRange.Value2 = srcRange.Value2

                        If this.AddWbName Then
                            this.WsMerge.Cells(destinationRow, srcRange.Column + rangeColumns) _
                                .Resize(rangeRows, 1).Value = FSO.GetBaseName(filePath)
                        End If

                        destinationRow = destinationRow + rangeRows
                        copyCount = copyCount + 1
                        Debug.Print "貼り付け対象ファイル名:" & filePath
                    End If
                End If

                wbData.Close SaveChanges:=False
                Set wbData = Nothing
            End If
        End If
    Next

Cleanup:
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    On Error GoTo 0

    Call CloseBook(wbData)

    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If

    Set CopyRanges = failedPaths
End Function

Private Sub ValidateSettings()
    Dim errString As String
    Dim hasFolder As Boolean
    Dim hasPaths As Boolean
    Dim mergeFolder As String
    Dim testRange As Range

    If this.SourceSheetName = "" Then
        errString = errString & "コピー元シート名が設定されていません" & vbCrLf
    End If

    If this.MergeSheetName = "" Then
        errString = errString & "マージ用シート名が設定されていません" & vbCrLf
    End If

    If this.CopyRangeAddress = "" Then
        errString = errString & "コピー範囲が設定されていません" & vbCrLf
    Else
        On Error Resume Next
        Set testRange = ThisWorkbook.Worksheets(1).Range(this.CopyRangeAddress)
        If Err.Number <> 0 Then
            errString = errString & "コピー範囲の指定が不正です: " & this.CopyRangeAddress & vbCrLf
        ElseIf testRange.Areas.Count <> 1 Then
            errString = errString & "コピー範囲は1つの連続した矩形にしてください" & vbCrLf
        ElseIf testRange.Rows.Count = testRange.Worksheet.Rows.Count Or testRange.Columns.Count = testRange.Worksheet.Columns.Count Then
            errString = errString & "行全体または列全体はコピー範囲に指定できません" & vbCrLf
        ElseIf this.AddWbName And testRange.Column + testRange.Columns.Count > testRange.Worksheet.Columns.Count Then
            errString = errString & "ブック名を追加する右隣の列がありません" & vbCrLf
        End If
        On Error GoTo 0
    End If

    hasFolder = (this.TargetFolderPath <> "")
    hasPaths = Not (this.TargetFilePathsCollection Is Nothing)

    If Not (hasFolder Xor hasPaths) Then
        If hasFolder Then
            errString = errString & "検索フォルダ(TargetFolderPath)とファイルパスのCollection(TargetFilePathsCollection)の両方が指定されています" & vbCrLf
        Else
            errString = errString & "検索フォルダ(TargetFolderPath)かファイルパスのCollection(TargetFilePathsCollection)のどちらかを指定してください" & vbCrLf
        End If
    End If

    If this.WbMergePath <> "" And Not FSO.FileExists(this.WbMergePath) Then
        mergeFolder = FSO.GetParentFolderName(this.WbMergePath)

        If Not FSO.FolderExists(mergeFolder) Then
            errString = errString & "マージ先ブックの保存先フォルダが存在しません: " & mergeFolder & vbCrLf
        End If

        If FileFormatOf(this.WbMergePath) = 0 Then
            errString = errString & "マージ先ブックの拡張子は xlsx / xlsm / xlsb / xls のいずれかにしてください" & vbCrLf
        End If
    End If

    If errString <> "" Then
        RaiseError ERangeMergerError.InvalidParams, errString
    End If
End Sub

Private Function CollectFilePaths() As Collection
    Dim paths As New Collection
    Dim fileName As String

    fileName = Dir(FSO.BuildPath(this.TargetFolderPath, this.FilePattern))
    Do While fileName <> ""
        If Left(fileName, 2) <> "~$" Then
            paths.Add FSO.BuildPath(this.TargetFolderPath, fileName)
        End If
        fileName = Dir()
    Loop

    Set CollectFilePaths = paths
End Function

Private Function FileFormatOf(ByVal filePath As String) As Long
    Select Case LCase(FSO.GetExtensionName(filePath))
        Case "xlsx": FileFormatOf = xlOpenXMLWorkbook
        Case "xlsm": FileFormatOf = xlOpenXMLWorkbookMacroEnabled
        Case "xlsb": FileFormatOf = xlExcel12
        Case "xls":  FileFormatOf = xlExcel8
        Case Else:   FileFormatOf = 0
    End Select
End Function

Private Sub CloseBook(ByVal wb As Workbook)
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
End Sub

Private Sub RestoreApplication()
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
End Sub

Private Function GetOpenBook(ByVal filePath As String) As Workbook
    On Error Resume Next
    Set GetOpenBook = Workbooks(FSO.GetFileName(filePath))
    If Err.Number <> 0 Then Set GetOpenBook = Nothing
    On Error GoTo 0
End Function

Private Function OpenBook(ByVal filePath As String, Optional ByVal isReadOnly As Boolean = True) As Workbook
    On Error Resume Next
    Set OpenBook = Workbooks.Open(fileName:=filePath, UpdateLinks:=0, ReadOnly:=isReadOnly)
    If Err.Number <> 0 Then
        Debug.Print "ファイルを開けませんでした:" & filePath & "," & Err.Description
        Set OpenBook = Nothing
    End If
    On Error GoTo 0
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(sheetName)
    If Err.Number <> 0 Then Set GetSheet = Nothing
    On Error GoTo 0
End Function

Private Function ErrMessage(ByVal code As ERangeMergerError) As String
    Select Case code
        Case ERangeMergerError.FolderNotFound
            ErrMessage = "指定されたフォルダが存在しません"
        Case ERangeMergerError.NoFiles
            ErrMessage = "対象のデータファイルがありません"
        Case ERangeMergerError.MergeBookUnavailable
            ErrMessage = "マージ先ブックを使用できません"
        Case ERangeMergerError.InvalidParams
            ErrMessage = "パラメータの指定が間違っています"
        Case Else
            ErrMessage = "不明なエラーです"
    End Select
End Function

Private Sub RaiseError(ByVal code As ERangeMergerError, Optional ByVal detail As String = "")
    Dim msg As String

    msg = ErrMessage(code)
    If detail <> "" Then msg = msg & vbCrLf & vbCrLf & detail

    Err.Raise code, "RangeMerger", msg
End Sub
