Option Explicit

Implements ILogger

#If VBA7 Then
Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" ( _
    ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, _
    ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
    ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
#Else
Private Declare Function WideCharToMultiByte Lib "kernel32" ( _
    ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, _
    ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, _
    ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
#End If

Private Const UTF8_CODE_PAGE As Long = 65001

Private State As LoggerState
Private TextFileStream As Object

Private Type TTextLogger
    TargetTextFilePath As String
    ResolvedTextFilePath As String
End Type

Private this As TTextLogger

Private Sub Class_Initialize()
    Set State = New LoggerState
End Sub

Private Sub Class_Terminate()
    Dispose
End Sub

Public Property Get TargetTextFilePath() As String
    TargetTextFilePath = this.TargetTextFilePath
End Property

Public Property Let TargetTextFilePath(ByVal Value As String)
    If State.IsPrepared Then
        Err.Raise vbObjectError + 1011, "TextLogger.TargetTextFilePath", "Prepare後はTargetTextFilePathを変更できません。"
    End If

    this.TargetTextFilePath = Value
    this.ResolvedTextFilePath = ""
End Property

Public Property Get ResolvedTextFilePath() As String
    ResolvedTextFilePath = this.ResolvedTextFilePath
End Property

Private Sub EnsurePrepared()
    If Not State.IsPrepared Then
        Err.Raise vbObjectError + 1003, "TextLogger", "Prepareを呼び出してからログを出力してください。"
    End If
End Sub

Private Function ResolveTextFilePath(ByVal TextFilePath As String) As String
    Dim fso As Object

    If TextFilePath = "" Then
        Err.Raise vbObjectError + 1010, "TextLogger.Prepare", "TargetTextFilePathが設定されていません。"
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")

    If IsAbsoluteTextFilePath(TextFilePath) Then
        ResolveTextFilePath = fso.GetAbsolutePathName(TextFilePath)
    Else
        If ThisWorkbook.Path = "" Then
            Err.Raise vbObjectError + 1012, "TextLogger.Prepare", "相対パスを解決できません。マクロブックを保存してください。"
        End If

        ResolveTextFilePath = fso.GetAbsolutePathName(ThisWorkbook.Path & Application.PathSeparator & TextFilePath)
    End If
End Function

Private Function IsAbsoluteTextFilePath(ByVal TextFilePath As String) As Boolean
    If Len(TextFilePath) >= 3 Then
        If Mid$(TextFilePath, 2, 1) = ":" Then
            IsAbsoluteTextFilePath = True
            Exit Function
        End If
    End If

    If Left$(TextFilePath, 2) = "\\" Then
        IsAbsoluteTextFilePath = True
    ElseIf Left$(TextFilePath, 1) = "\\" Or Left$(TextFilePath, 1) = "/" Then
        IsAbsoluteTextFilePath = True
    End If
End Function

Private Sub ValidateTextFilePath(ByVal ResolvedPath As String)
    Dim fso As Object
    Dim parentFolder As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    parentFolder = fso.GetParentFolderName(ResolvedPath)

    If parentFolder = "" Then
        Err.Raise vbObjectError + 1013, "TextLogger.Prepare", "出力先ディレクトリを取得できません。"
    End If

    If Not fso.FolderExists(parentFolder) Then
        Err.Raise vbObjectError + 1014, "TextLogger.Prepare", "出力先ディレクトリが存在しません。"
    End If

    If fso.FileExists(ResolvedPath) Then
        If (GetAttr(ResolvedPath) And vbDirectory) = vbDirectory Then
            Err.Raise vbObjectError + 1015, "TextLogger.Prepare", "出力先パスがディレクトリです。"
        End If
    End If
End Sub

Private Sub ILogger_Prepare()
    If State.IsPrepared Then Exit Sub

    this.ResolvedTextFilePath = ResolveTextFilePath(this.TargetTextFilePath)
    ValidateTextFilePath this.ResolvedTextFilePath

    Set TextFileStream = CreateObject("ADODB.Stream")

    On Error GoTo OpenError
    TextFileStream.Type = 1
    TextFileStream.Open

    If Len(Dir$(this.ResolvedTextFilePath)) > 0 Then
        TextFileStream.LoadFromFile this.ResolvedTextFilePath
    End If

    TextFileStream.Position = TextFileStream.Size
    State.Prepare
    Exit Sub

OpenError:
    If Not TextFileStream Is Nothing Then
        If TextFileStream.State <> 0 Then TextFileStream.Close
    End If
    Set TextFileStream = Nothing
    Err.Raise vbObjectError + 1018, "TextLogger.Prepare", "テキストファイルを開けませんでした。"
End Sub

Private Sub ILogger_Dispose()
    If Not TextFileStream Is Nothing Then
        On Error GoTo CloseError
        TextFileStream.SaveToFile this.ResolvedTextFilePath, 2
        TextFileStream.Close
        Set TextFileStream = Nothing
    End If

    State.Dispose
    this.ResolvedTextFilePath = ""
    Exit Sub

CloseError:
    If TextFileStream.State <> 0 Then TextFileStream.Close
    Set TextFileStream = Nothing
    State.Dispose
    this.ResolvedTextFilePath = ""
    Err.Raise vbObjectError + 1019, "TextLogger.Dispose", "テキストファイルを閉じられませんでした。"
End Sub

Private Sub WriteLine(ByVal LineText As String)
    Dim utf8Bytes() As Byte

    EnsurePrepared

    If TextFileStream Is Nothing Then
        Err.Raise vbObjectError + 1018, "TextLogger.WriteLine", "テキストファイルが開かれていません。"
    End If

    utf8Bytes = GetUtf8Bytes(LineText & vbCrLf)

    On Error GoTo WriteError
    TextFileStream.Write utf8Bytes
    Exit Sub

WriteError:
    Err.Raise vbObjectError + 1016, "TextLogger.WriteLine", "テキストファイルへの書き込みに失敗しました。"
End Sub

#If VBA7 Then
Private Function GetUtf8Bytes(ByVal Text As String) As Byte()
#Else
Private Function GetUtf8Bytes(ByVal Text As String) As Byte()
#End If
    Dim byteCount As Long
    Dim encodedBytes() As Byte

    On Error GoTo ConversionError

    byteCount = WideCharToMultiByte(UTF8_CODE_PAGE, 0, StrPtr(Text), Len(Text), 0, 0, 0, 0)
    If byteCount <= 0 Then Err.Raise vbObjectError + 1017, "TextLogger.GetUtf8Bytes", "UTF-8への変換に失敗しました。"

    ReDim encodedBytes(0 To byteCount - 1)
    WideCharToMultiByte UTF8_CODE_PAGE, 0, StrPtr(Text), Len(Text), VarPtr(encodedBytes(0)), byteCount, 0, 0

    GetUtf8Bytes = encodedBytes
    Exit Function

ConversionError:
    Err.Raise vbObjectError + 1017, "TextLogger.GetUtf8Bytes", "UTF-8への変換に失敗しました。"
End Function

Private Sub ILogger_WriteMessage(ByVal Message As String)
    WriteLine Message
End Sub

Private Sub ILogger_WriteCountedMessage(ByVal Message As String)
    EnsurePrepared
    State.IncrementCounter
    WriteLine State.FormatCounter() & ":" & Message
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    WriteLine State.FormatTimestamp(Label)
End Sub

Private Sub ILogger_WriteStartTimestamp()
    WriteLine State.FormatStartTimestamp()
End Sub

Private Sub ILogger_WriteEndTimestamp()
    WriteLine State.FormatEndTimestamp()
End Sub

'-------- Public wrapper methods --------
Public Sub Prepare()
    ILogger_Prepare
End Sub

Public Sub Dispose()
    ILogger_Dispose
End Sub

Public Sub WriteMessage(ByVal Message As String)
    ILogger_WriteMessage Message
End Sub

Public Sub WriteCountedMessage(ByVal Message As String)
    ILogger_WriteCountedMessage Message
End Sub

Public Sub WriteTimestamp(ByVal Label As String)
    ILogger_WriteTimestamp Label
End Sub

Public Sub WriteStartTimestamp()
    ILogger_WriteStartTimestamp
End Sub

Public Sub WriteEndTimestamp()
    ILogger_WriteEndTimestamp
End Sub