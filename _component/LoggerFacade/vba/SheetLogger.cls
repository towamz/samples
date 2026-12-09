Option Explicit

Implements ILogger

Private State As LoggerState

Private Type TSheetLogger
    TargetWorksheet As Worksheet
    NextRow As Long
End Type

Private this As TSheetLogger

Private Sub Class_Initialize()
    Set State = New LoggerState
    this.NextRow = 0
End Sub

Private Sub Class_Terminate()
    Dispose
End Sub

Public Property Get TargetWorksheet() As Worksheet
    Set TargetWorksheet = this.TargetWorksheet
End Property

Public Property Set TargetWorksheet(ByVal Value As Worksheet)
    Set this.TargetWorksheet = Value
End Property

Private Sub EnsurePrepared()
    If Not State.IsPrepared Then
        Err.Raise vbObjectError + 1003, "SheetLogger", "Prepareを呼び出してからログを出力してください。"
    End If
End Sub

Private Sub ILogger_Prepare()
    If State.IsPrepared Then Exit Sub

    If this.TargetWorksheet Is Nothing Then
        Err.Raise vbObjectError + 1004, "SheetLogger.Prepare", "TargetWorksheetが設定されていません。"
    End If

    With this.TargetWorksheet
        this.NextRow = .Cells(.Rows.Count, 1).End(xlUp).Row + 1

        If this.NextRow = 2 Then
            If Len(.Cells(1, 1).Text) = 0 Then
                this.NextRow = 1
            End If
        End If
    End With

    State.Prepare
End Sub

Private Sub ILogger_Dispose()
    State.Dispose
    Set this.TargetWorksheet = Nothing
    this.NextRow = 0
End Sub

Private Sub ILogger_WriteMessage(ByVal Message As String)
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = Message
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteCountedMessage(ByVal Message As String)
    EnsurePrepared
    State.IncrementCounter
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatCounter() & ":" & Message
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatTimestamp(Label)
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteStartTimestamp()
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatStartTimestamp()
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteEndTimestamp()
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatEndTimestamp()
    this.NextRow = this.NextRow + 1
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
