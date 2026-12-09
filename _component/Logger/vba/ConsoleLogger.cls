Option Explicit

Implements ILogger

Private State As LoggerState

Private Sub Class_Initialize()
    Set State = New LoggerState
End Sub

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

Public Property Get CounterDigits() As Long
    CounterDigits = State.CounterDigits
End Property

Public Property Let CounterDigits(ByVal Value As Long)
    State.CounterDigits = Value
End Property

Public Sub SetCounterLabelMessage(ByVal CounterIndex As Long, Optional ByVal CounterLabel As Variant, Optional ByVal CounterMessage As Variant)
    State.SetCounterLabelMessage CounterIndex, CounterLabel, CounterMessage
End Sub

Public Function GetCounterLabel(ByVal CounterIndex As Long) As String
    GetCounterLabel = State.GetCounterLabel(CounterIndex)
End Function

Public Function GetCounterMessage(ByVal CounterIndex As Long) As String
    GetCounterMessage = State.GetCounterMessage(CounterIndex)
End Function

Private Sub ILogger_Prepare()
    State.Prepare
End Sub

Private Sub ILogger_Dispose(Optional ByVal KeepCounterLabels As Boolean = False, Optional ByVal KeepCounterMessages As Boolean = False)
    State.Dispose KeepCounterLabels, KeepCounterMessages
End Sub

Private Sub ILogger_WriteMessage(ByVal Message As String)
    Debug.Print State.FormatElapsedPrefix() & Message
End Sub

Private Sub ILogger_WriteCountedMessage(Optional ByVal Message As String = "", Optional ByVal CounterIndex As Long = 0)
    State.IncrementCounter CounterIndex
    Debug.Print State.FormatElapsedPrefix() & State.FormatCounter(CounterIndex) & ":" & State.ResolveMessage(Message, CounterIndex)
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    Debug.Print State.FormatTimestamp(Label)
End Sub

Private Sub ILogger_WriteStartTimestamp()
    Debug.Print State.FormatTimestamp(State.StartLabel)
End Sub

Private Sub ILogger_WriteEndTimestamp()
    ILogger_WriteTimestamp State.EndLabel
End Sub

Private Sub ILogger_SetCounterLabelMessage(ByVal CounterIndex As Long, Optional ByVal CounterLabel As Variant, Optional ByVal CounterMessage As Variant)
    State.SetCounterLabelMessage CounterIndex, CounterLabel, CounterMessage
End Sub

Private Function ILogger_GetCounterLabel(ByVal CounterIndex As Long) As String
    ILogger_GetCounterLabel = State.GetCounterLabel(CounterIndex)
End Function

Private Function ILogger_GetCounterMessage(ByVal CounterIndex As Long) As String
    ILogger_GetCounterMessage = State.GetCounterMessage(CounterIndex)
End Function

Private Property Get ILogger_CounterDigits() As Long
    ILogger_CounterDigits = State.CounterDigits
End Property

Private Property Let ILogger_CounterDigits(ByVal Value As Long)
    State.CounterDigits = Value
End Property

Private Property Get ILogger_TimestampFormat() As String
    ILogger_TimestampFormat = State.TimestampFormat
End Property

Private Property Let ILogger_TimestampFormat(ByVal Value As String)
    State.TimestampFormat = Value
End Property

Private Property Get ILogger_StartLabel() As String
    ILogger_StartLabel = State.StartLabel
End Property

Private Property Let ILogger_StartLabel(ByVal Value As String)
    State.StartLabel = Value
End Property

Private Property Get ILogger_EndLabel() As String
    ILogger_EndLabel = State.EndLabel
End Property

Private Property Let ILogger_EndLabel(ByVal Value As String)
    State.EndLabel = Value
End Property

Private Property Get ILogger_DefaultMessage() As String
    ILogger_DefaultMessage = State.DefaultMessage
End Property

Private Property Let ILogger_DefaultMessage(ByVal Value As String)
    State.DefaultMessage = Value
End Property

Private Property Get ILogger_StartTimestamp() As Date
    ILogger_StartTimestamp = State.StartTimestamp
End Property

Private Function ILogger_GetElapsedSeconds() As Double
    ILogger_GetElapsedSeconds = State.GetElapsedSeconds()
End Function

Private Function ILogger_FormatElapsedTime() As String
    ILogger_FormatElapsedTime = State.FormatElapsedTime()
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

'-------- Public wrapper methods --------
Public Sub Prepare()
    ILogger_Prepare
End Sub

Public Sub Dispose(Optional ByVal KeepCounterLabels As Boolean = False, Optional ByVal KeepCounterMessages As Boolean = False)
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
