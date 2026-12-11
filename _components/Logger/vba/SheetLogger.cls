Option Explicit

Implements ILogger

Private State As LoggerState

Private Type TSheetLogger
    TargetWorksheet As Worksheet
    NextRow As Long
    KeepSheet As Boolean
End Type

Private this As TSheetLogger

Private Sub Class_Initialize()
    Set State = New LoggerState
    this.NextRow = 1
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

Public Property Get DefaultMessage() As String
    DefaultMessage = State.DefaultMessage
End Property

Public Property Let DefaultMessage(ByVal Value As String)
    State.DefaultMessage = Value
End Property

Public Property Get TimestampFormat() As String
    TimestampFormat = State.TimestampFormat
End Property

Public Property Let TimestampFormat(ByVal Value As String)
    State.TimestampFormat = Value
End Property

Public Property Get CounterDigits() As Long
    CounterDigits = State.CounterDigits
End Property

Public Property Let CounterDigits(ByVal Value As Long)
    State.CounterDigits = Value
End Property

Public Property Get StartLabel() As String
    StartLabel = State.StartLabel
End Property

Public Property Let StartLabel(ByVal Value As String)
    State.StartLabel = Value
End Property

Public Property Get EndLabel() As String
    EndLabel = State.EndLabel
End Property

Public Property Let EndLabel(ByVal Value As String)
    State.EndLabel = Value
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
        If Len(.Cells(.Rows.Count, 1).End(-4162).Text) = 0 Then
            this.NextRow = 1
        Else
            this.NextRow = .Cells(.Rows.Count, 1).End(-4162).Row + 1
        End If
    End With

    this.KeepSheet = False

    State.Prepare
End Sub

Private Sub ILogger_Dispose(Optional ByVal KeepCounterLabels As Boolean = False, Optional ByVal KeepCounterMessages As Boolean = False)
    State.Dispose KeepCounterLabels, KeepCounterMessages

    If Not this.KeepSheet Then
        Set this.TargetWorksheet = Nothing
        this.NextRow = 0
    End If
End Sub

Private Sub ILogger_WriteMessage(ByVal Message As String)
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatElapsedPrefix() & Message
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteCountedMessage(Optional ByVal Message As String = "", Optional ByVal CounterIndex As Long = 0)
    EnsurePrepared
    State.IncrementCounter CounterIndex
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatElapsedPrefix() & State.FormatCounter(CounterIndex) & ":" & State.ResolveMessage(Message, CounterIndex)
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatTimestamp(Label)
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteStartTimestamp()
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = State.FormatTimestamp(State.StartLabel)
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteEndTimestamp()
    ILogger_WriteTimestamp State.EndLabel
End Sub

Private Property Get ILogger_StartTimestamp() As Date
    ILogger_StartTimestamp = State.StartTimestamp
End Property

Private Function ILogger_GetElapsedSeconds() As Double
    ILogger_GetElapsedSeconds = State.GetElapsedSeconds()
End Function

Private Function ILogger_FormatElapsedTime() As String
    ILogger_FormatElapsedTime = State.FormatElapsedTime()
End Function

'-------- Public wrapper methods --------
Public Sub Prepare()
    ILogger_Prepare
End Sub

Public Sub Dispose(Optional ByVal KeepCounterLabels As Boolean = False, Optional ByVal KeepCounterMessages As Boolean = False, Optional ByVal KeepSheet As Boolean = False)
    this.KeepSheet = KeepSheet
    ILogger_Dispose KeepCounterLabels, KeepCounterMessages
End Sub

Public Sub WriteMessage(ByVal Message As String)
    ILogger_WriteMessage Message
End Sub

Public Sub WriteCountedMessage(Optional ByVal Message As String = "", Optional ByVal CounterIndex As Long = 0)
    ILogger_WriteCountedMessage Message, CounterIndex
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

Public Sub SetCounterLabelMessage(ByVal CounterIndex As Long, Optional ByVal CounterLabel As Variant, Optional ByVal CounterMessage As Variant)
    State.SetCounterLabelMessage CounterIndex, CounterLabel, CounterMessage
End Sub

Public Function GetCounterLabel(ByVal CounterIndex As Long) As String
    GetCounterLabel = State.GetCounterLabel(CounterIndex)
End Function

Public Function GetCounterMessage(ByVal CounterIndex As Long) As String
    GetCounterMessage = State.GetCounterMessage(CounterIndex)
End Function

Public Property Get StartTimestamp() As Date
    StartTimestamp = State.StartTimestamp
End Property

Public Function GetElapsedSeconds() As Double
    GetElapsedSeconds = State.GetElapsedSeconds()
End Function

Public Function FormatElapsedTime() As String
    FormatElapsedTime = State.FormatElapsedTime()
End Function
