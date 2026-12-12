Option Explicit

'内部状態はthisにまとめる(フィールド名はプロパティ名と同名)
Private Type TSheetMerger
    TargetFolderPath As String               '検索フォルダ
    FilePattern As String                    'ファイル名のワイルドカード(例: *.xlsx)
    TargetFilePathsCollection As Collection  '対象ファイルのフルパスを入れたCollection
    WsDataName As String                     'コピーするシート名(各データブックに共通)
    WbMergePath As String                    'マージ先ブックのパス(空ならこのブック)

    'MergeSheets実行中の状態
    WbMerge As Workbook                      'マージ先ブック
End Type

Private Enum ESheetMergerError
    FolderNotFound = vbObjectError + 1090
    NoFiles = vbObjectError + 1091
    MergeBookUnavailable = vbObjectError + 1092
    InvalidParams = vbObjectError + 1099
End Enum

Private this As TSheetMerger
Private FSO As Object


'--------対象ファイルの指定(TargetFolderPath と TargetFilePathsCollection はどちらか一方だけ)--------
'検索フォルダ(相対パスはこのブックのフォルダ基準。空文字で指定を解除する)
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
        RaiseError ESheetMergerError.FolderNotFound, folderString
    End If

    this.TargetFolderPath = folderString
End Property

'ファイル名のワイルドカード(例: *.xlsx)。TargetFolderPathを指定したときだけ使われる
Public Property Let FilePattern(ByVal patternString As String)
    this.FilePattern = patternString
End Property

'対象ファイルのフルパスを入れたCollection(Nothingで指定を解除する)
Public Property Set TargetFilePathsCollection(ByVal FilePathsCollection As Collection)
    Set this.TargetFilePathsCollection = FilePathsCollection
End Property
'--------対象ファイルの指定終わり--------

'コピーするシート名(各データブックに共通の名前)
Public Property Let WsDataName(ByVal worksheetString As String)
    this.WsDataName = worksheetString
End Property

'マージ先ブックのパス(相対パスはこのブックのフォルダ基準)
'指定なし: このブックにコピーする
'指定あり・ファイルあり: そのブックを開いて(すでに開いていればそのまま)、末尾に追加する
'指定あり・ファイルなし: そのパスに新規ブックを作成して、すぐに保存する(空文字で指定を解除する)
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


Private Sub Class_Initialize()
    Set FSO = CreateObject("Scripting.FileSystemObject")

    'TargetFolderPathとTargetFilePathsCollectionは未指定が既定(どちらか一方を必ず指定する)
    this.FilePattern = "*.xlsx"
End Sub

Private Sub Class_Terminate()
    Set FSO = Nothing
    Set this.TargetFilePathsCollection = Nothing
    Set this.WbMerge = Nothing
End Sub

Public Sub PrintSettings()
    Debug.Print "TargetFolderPath:" & vbTab & this.TargetFolderPath
    Debug.Print "FilePattern:" & vbTab & this.FilePattern

    If this.TargetFilePathsCollection Is Nothing Then
        Debug.Print "TargetFilePathsCollection:" & vbTab & "(指定なし)"
    Else
        Debug.Print "TargetFilePathsCollection:" & vbTab & this.TargetFilePathsCollection.Count & "件"
    End If

    Debug.Print "WsDataName:" & vbTab & this.WsDataName

    If this.WbMergePath = "" Then
        Debug.Print "WbMergePath:" & vbTab & "(指定なし: このブック)"
    Else
        Debug.Print "WbMergePath:" & vbTab & this.WbMergePath
    End If
End Sub


'各データブックの指定シートを、シートごとマージ先ブックの末尾にコピーする
'対象ファイルは、TargetFilePathsCollectionの指定があればそれを、なければTargetFolderPathとFilePatternで検索したファイルを使う
Public Sub MergeSheets()
    Dim filePaths As Collection
    Dim failedPaths As Collection
    Dim failedPath As Variant
    Dim copyCount As Long
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    '■■■■■ログ出力■■■■■
    Debug.Print "プログラム開始時間:" & Format(Now(), "yyyymmdd-hhmmss")
    '■■■■■ログ出力終了■■■■■


    '■■■■■初期確認■■■■■
    Call ValidateSettings
    '■■■■■初期確認終了■■■■■


    '■■■■■1.データファイルのパスを取得■■■■■
    If this.TargetFilePathsCollection Is Nothing Then
        Set filePaths = CollectFilePaths()
    Else
        Set filePaths = this.TargetFilePathsCollection
    End If

    If filePaths.Count = 0 Then
        RaiseError ESheetMergerError.NoFiles
    End If
    '■■■■■1.データファイルのパスを取得終了■■■■■


    '■■■■■2.マージ先ブックを用意して、データファイルのシートをコピーする■■■■■
    '途中でエラーが起きても、Cleanupで設定を元に戻す
    On Error GoTo Cleanup
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Call PrepareMergeBook
    Set failedPaths = CopySheets(filePaths, copyCount)

    'マージ先ブックを保存する(閉じない)
    this.WbMerge.Save
    Set this.WbMerge = Nothing

Cleanup:
    'エラー情報を退避してから、設定を元に戻す
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    On Error GoTo 0

    Call RestoreApplication

    'エラーがあった場合は、後始末のあとで改めて投げる
    If errNum <> 0 Then
        Err.Raise errNum, errSrc, errDesc
    End If
    '■■■■■2.マージ先ブックを用意して、データファイルのシートをコピーする終了■■■■■


    '■■■■■3.失敗したブックの出力■■■■■
    '出力した行をコードに貼り付けて、Collectionを作って再実行できる形にする
    If failedPaths.Count <> 0 Then
        Debug.Print "'コピーに失敗したファイル"
        For Each failedPath In failedPaths
            Debug.Print "paths.Add """ & failedPath & """"
        Next
    End If
    '■■■■■3.失敗したブックの出力終了■■■■■


    '■■■■■ログ出力■■■■■
    If this.WbMergePath = "" Then
        Debug.Print "マージ先ブック:" & ThisWorkbook.Name
    Else
        Debug.Print "マージ先ブック:" & this.WbMergePath
    End If
    Debug.Print "コピーしたシート数:" & copyCount
    Debug.Print "プログラム終了時間:" & Format(Now(), "yyyymmdd-hhmmss")
    '■■■■■ログ出力終了■■■■■

End Sub


'マージ先ブックを用意する(this.WbMergeに入れる)
Private Sub PrepareMergeBook()
    Dim mergePath As String
    Dim wbOpened As Workbook
    Dim wbNew As Workbook
    Dim errNum As Long
    Dim errDesc As String

    Set this.WbMerge = Nothing
    mergePath = this.WbMergePath

    If mergePath = "" Then
        '指定がない場合は、このブックにまとめる
        Set this.WbMerge = ThisWorkbook
    Else
        Set wbOpened = GetOpenBook(mergePath)

        If Not wbOpened Is Nothing Then
            'すでに開いている場合は、そのブックを使う
            If StrComp(wbOpened.FullName, mergePath, vbTextCompare) <> 0 Then
                RaiseError ESheetMergerError.MergeBookUnavailable, "同名の別のブックが開いています: " & wbOpened.FullName
            End If

            Set this.WbMerge = wbOpened

        ElseIf FSO.FileExists(mergePath) Then
            '既存のファイルは、書き込める状態で開く
            Set this.WbMerge = OpenBook(mergePath, False)

            If this.WbMerge Is Nothing Then
                RaiseError ESheetMergerError.MergeBookUnavailable, mergePath
            End If

        Else
            '指定のファイルがなければ、空白のシートが1枚だけの新規ブックを作り、すぐに指定のパスで保存する
            Set wbNew = Workbooks.Add(xlWBATWorksheet)

            On Error Resume Next
            wbNew.SaveAs fileName:=mergePath, FileFormat:=FileFormatOf(mergePath)
            errNum = Err.Number
            errDesc = Err.Description
            On Error GoTo 0

            If errNum <> 0 Then
                '保存できなかった新規ブックは、閉じて止める
                wbNew.Close SaveChanges:=False
                RaiseError ESheetMergerError.MergeBookUnavailable, mergePath & "," & errDesc
            End If

            Set this.WbMerge = wbNew
        End If
    End If

    '読み取り専用のブックには、コピーしても保存できないので、ここで止める(どの場合にも共通)
    If this.WbMerge.ReadOnly Then
        RaiseError ESheetMergerError.MergeBookUnavailable, "読み取り専用で開かれています: " & this.WbMerge.FullName
    End If
End Sub


'各ブックの指定シートを、マージ先ブックの末尾にコピーする
'戻り値: 失敗したブックのフルパス(すでに開いている・開けない・コピーできない場合。なければ0件のCollection)
Private Function CopySheets(ByVal filePaths As Collection, ByRef copyCount As Long) As Collection
    Dim failedPaths As New Collection
    Dim filePath As Variant
    Dim wbData As Workbook
    Dim wsData As Worksheet
    Dim wsNew As Worksheet
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    '想定外のエラーでも、開いたままのブックを閉じてから呼び出し元に返す
    On Error GoTo Cleanup

    For Each filePath In filePaths

        '直接指定モードでも、Excelの一時ファイルは対象外にする
        If Left(FSO.GetFileName(CStr(filePath)), 2) = "~$" Then
            Debug.Print "Excel一時ファイルは対象外:" & filePath
        ElseIf Not GetOpenBook(filePath) Is Nothing Then
            'すでに開いているブックは、閉じてしまわないよう対象外にして、失敗として記録する
            Debug.Print "すでに開いているファイル名:" & filePath
            failedPaths.Add filePath
        Else
            'マージ対象データブックを取得(開けない場合はNothing)
            Set wbData = OpenBook(filePath)

            If wbData Is Nothing Then
                '開けなかったブックは失敗として記録する
                failedPaths.Add filePath
            Else
                'コピー対象シートを取得(ない場合はNothing)
                Set wsData = GetSheet(wbData, this.WsDataName)

                If wsData Is Nothing Then
                    'シートがないのは、このブックの内容の問題なので、失敗には含めない
                    Debug.Print "対象シートなしファイル名:" & filePath
                Else
                    'マージ先ブックの末尾にシートごとコピーする(失敗した場合はNothing)
                    Set wsNew = CopySheet(wsData, this.WbMerge)

                    If wsNew Is Nothing Then
                        failedPaths.Add filePath
                    Else
                        'シート名を元のブック名にする(変更できない場合は、そのまま残してログに出す)
                        Call RenameSheet(wsNew, UniqueSheetName(this.WbMerge, FSO.GetBaseName(filePath)))
                        copyCount = copyCount + 1

                        'ログ出力
                        Debug.Print "コピー対象ファイル名,シート名:" & filePath & "," & wsNew.Name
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

    Set CopySheets = failedPaths
End Function


Private Sub ValidateSettings()
    Dim errString As String
    Dim hasFolder As Boolean
    Dim hasPaths As Boolean
    Dim mergeFolder As String

    If this.WsDataName = "" Then
        errString = errString & "データシート名が設定されていません" & vbCrLf
    End If

    hasFolder = (this.TargetFolderPath <> "")
    hasPaths = Not (this.TargetFilePathsCollection Is Nothing)

    '検索フォルダとファイルパスのCollectionは、どちらか一方だけを指定する(XOR)
    If Not (hasFolder Xor hasPaths) Then
        If hasFolder Then
            errString = errString & "検索フォルダ(TargetFolderPath)とファイルパスのCollection(TargetFilePathsCollection)の両方が指定されています。どちらか一方だけを指定してください" & vbCrLf
        Else
            errString = errString & "検索フォルダ(TargetFolderPath)かファイルパスのCollection(TargetFilePathsCollection)のどちらかを指定してください" & vbCrLf
        End If
    End If

    'マージ先ブックが新規作成になる場合は、保存先フォルダと拡張子を確認する
    If this.WbMergePath <> "" Then
        If Not FSO.FileExists(this.WbMergePath) Then
            mergeFolder = FSO.GetParentFolderName(this.WbMergePath)

            If Not FSO.FolderExists(mergeFolder) Then
                errString = errString & "マージ先ブックの保存先フォルダが存在しません: " & mergeFolder & vbCrLf
            End If

            If FileFormatOf(this.WbMergePath) = 0 Then
                errString = errString & "マージ先ブックの拡張子は xlsx / xlsm / xlsb / xls のいずれかにしてください" & vbCrLf
            End If
        End If
    End If

    'エラーがあった場合はエラーを投げる
    If errString <> "" Then
        RaiseError ESheetMergerError.InvalidParams, errString
    End If
End Sub

'検索フォルダ内のファイルのフルパスをCollectionに集める
'(Dirは入れ子で使えないため、ブックを開く前に全部集める)
Private Function CollectFilePaths() As Collection
    Dim paths As New Collection
    Dim fileName As String

    fileName = Dir(FSO.BuildPath(this.TargetFolderPath, this.FilePattern))
    Do While fileName <> ""
        'Excelの一時ファイル(~$で始まるファイル)は対象外
        If Left(fileName, 2) <> "~$" Then
            paths.Add FSO.BuildPath(this.TargetFolderPath, fileName)
        End If
        fileName = Dir()
    Loop

    Set CollectFilePaths = paths
End Function

'拡張子から、SaveAsのファイル形式を返す(対応していない拡張子は0)
Private Function FileFormatOf(ByVal filePath As String) As Long
    Select Case LCase(FSO.GetExtensionName(filePath))
        Case "xlsx": FileFormatOf = xlOpenXMLWorkbook
        Case "xlsm": FileFormatOf = xlOpenXMLWorkbookMacroEnabled
        Case "xlsb": FileFormatOf = xlExcel12
        Case "xls":  FileFormatOf = xlExcel8
        Case Else:   FileFormatOf = 0
    End Select
End Function

'開いたままのブックを閉じる
Private Sub CloseBook(ByVal wb As Workbook)
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
End Sub

'Applicationの設定を元に戻す
Private Sub RestoreApplication()
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
End Sub

'すでに開いているブックを取得する。開いていない場合はNothingを返す
'(Excelは同名のブックを同時に開けないので、ファイル名で探す)
Private Function GetOpenBook(ByVal filePath As String) As Workbook
    On Error Resume Next
    Set GetOpenBook = Workbooks(FSO.GetFileName(filePath))

    If Err.Number <> 0 Then
        Set GetOpenBook = Nothing
    End If
    On Error GoTo 0
End Function

'ブックを開く(既定は読み取り専用)。開けない場合はログを出してNothingを返す
Private Function OpenBook(ByVal filePath As String, Optional ByVal isReadOnly As Boolean = True) As Workbook
    On Error Resume Next
    Set OpenBook = Workbooks.Open(fileName:=filePath, UpdateLinks:=0, ReadOnly:=isReadOnly)

    If Err.Number <> 0 Then
        Debug.Print "ファイルを開けませんでした:" & filePath & "," & Err.Description
        Set OpenBook = Nothing
    End If
    On Error GoTo 0
End Function

'シートを取得する。ない場合はNothingを返す
Private Function GetSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(sheetName)

    If Err.Number <> 0 Then
        Set GetSheet = Nothing
    End If
    On Error GoTo 0
End Function

'シートを指定ブックの末尾にコピーする。失敗した場合はログを出してNothingを返す
Private Function CopySheet(ByVal wsSrc As Worksheet, ByVal wbDest As Workbook) As Worksheet
    On Error Resume Next
    wsSrc.Copy After:=wbDest.Worksheets(wbDest.Worksheets.Count)

    If Err.Number <> 0 Then
        Debug.Print "シートをコピーできませんでした:" & wsSrc.Parent.Name & "," & Err.Description
        Set CopySheet = Nothing
    Else
        'コピーしたシートは末尾に入る
        Set CopySheet = wbDest.Worksheets(wbDest.Worksheets.Count)
    End If
    On Error GoTo 0
End Function

'シート名を変更する。変更できない場合は、止めずにログだけ出す
Private Sub RenameSheet(ByVal ws As Worksheet, ByVal newName As String)
    On Error Resume Next
    ws.Name = newName

    If Err.Number <> 0 Then
        Debug.Print "シート名を変更できませんでした:" & newName & "," & Err.Description
    End If
    On Error GoTo 0
End Sub

'シート名として使える形に整え、既存シートと重ならない名前を返す
Private Function UniqueSheetName(ByVal wb As Workbook, ByVal baseName As String) As String
    Dim ch As Variant
    Dim candidate As String
    Dim suffix As String
    Dim i As Long

    'シート名に使えない文字を置き換える
    For Each ch In Array(":", "\", "/", "?", "*", "[", "]")
        baseName = Replace(baseName, ch, "_")
    Next

    '31文字までに切る
    candidate = Left(baseName, 31)

    '重複する場合は末尾に連番を付ける(連番の分だけ元の名前を切る)
    i = 1
    Do While Not GetSheet(wb, candidate) Is Nothing
        i = i + 1
        suffix = "_" & i
        candidate = Left(baseName, 31 - Len(suffix)) & suffix
    Loop

    UniqueSheetName = candidate
End Function

'エラー番号に対応するメッセージ(エラーを追加するときはCaseを足す)
Private Function ErrMessage(ByVal code As ESheetMergerError) As String
    Select Case code
        Case ESheetMergerError.FolderNotFound
            ErrMessage = "指定されたフォルダが存在しません"
        Case ESheetMergerError.NoFiles
            ErrMessage = "対象のデータファイルがありません"
        Case ESheetMergerError.MergeBookUnavailable
            ErrMessage = "マージ先ブックを使用できません"
        Case ESheetMergerError.InvalidParams
            ErrMessage = "パラメータの指定が間違っています。"
        Case Else
            ErrMessage = "不明なエラーです"
    End Select
End Function

'エラーを発生させる(detailは補足情報で、あればメッセージの後ろに付ける)
Private Sub RaiseError(ByVal code As ESheetMergerError, Optional ByVal detail As String = "")
    Dim msg As String

    msg = ErrMessage(code)
    If detail <> "" Then msg = msg & vbCrLf & vbCrLf & detail

    Err.Raise code, "SheetMerger", msg
End Sub
