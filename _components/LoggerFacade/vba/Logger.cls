Option Explicit

Implements ILogger

Private DelegateLogger As ILogger

Private Sub Class_Initialize()
    UseConsole
End Sub

Private Sub Class_Terminate()
    If Not DelegateLogger Is Nothing Then
        On Error Resume Next
        DelegateLogger.Dispose
    End If
End Sub

Public Property Get TargetLogger() As ILogger
    Set TargetLogger = DelegateLogger
End Property

Public Sub UseConsole()
    ReplaceLogger New ConsoleLogger
End Sub

Public Sub UseSheet(ByVal TargetWorksheet As Worksheet)
    Dim sheetLogger As SheetLogger

    If TargetWorksheet Is Nothing Then
        Err.Raise vbObjectError + 1021, "Logger.UseSheet", "TargetWorksheetが設定されていません。"
    End If

    Set sheetLogger = New SheetLogger
    Set sheetLogger.TargetWorksheet = TargetWorksheet
    ReplaceLogger sheetLogger
End Sub

Public Sub UseText(ByVal TargetTextFilePath As String)
    Dim textLogger As TextLogger

    If TargetTextFilePath = "" Then
        Err.Raise vbObjectError + 1022, "Logger.UseText", "TargetTextFilePathが設定されていません。"
    End If

    Set textLogger = New TextLogger
    textLogger.TargetTextFilePath = TargetTextFilePath
    ReplaceLogger textLogger
End Sub

Public Sub SetLogger(ByVal Value As ILogger)
    If Value Is Nothing Then
        Err.Raise vbObjectError + 1020, "Logger.SetLogger", "DelegateLoggerが設定されていません。"
    End If

    ReplaceLogger Value
End Sub

Private Sub ReplaceLogger(ByVal Value As ILogger)
    If Not DelegateLogger Is Nothing Then
        On Error Resume Next
        DelegateLogger.Dispose
        On Error GoTo 0
    End If

    Set DelegateLogger = Value
End Sub

Private Sub EnsureDelegate()
    If DelegateLogger Is Nothing Then
        Err.Raise vbObjectError + 1020, "Logger", "DelegateLoggerが設定されていません。"
    End If
End Sub

Private Sub ILogger_Prepare()
    EnsureDelegate
    DelegateLogger.Prepare
End Sub

Private Sub ILogger_Dispose()
    EnsureDelegate
    DelegateLogger.Dispose
End Sub

Private Sub ILogger_WriteMessage(ByVal Message As String)
    EnsureDelegate
    DelegateLogger.WriteMessage Message
End Sub

Private Sub ILogger_WriteCountedMessage(ByVal Message As String)
    EnsureDelegate
    DelegateLogger.WriteCountedMessage Message
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    EnsureDelegate
    DelegateLogger.WriteTimestamp Label
End Sub

Private Sub ILogger_WriteStartTimestamp()
    EnsureDelegate
    DelegateLogger.WriteStartTimestamp
End Sub

Private Sub ILogger_WriteEndTimestamp()
    EnsureDelegate
    DelegateLogger.WriteEndTimestamp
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
