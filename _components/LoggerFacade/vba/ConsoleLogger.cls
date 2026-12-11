Option Explicit

Implements ILogger

Private State As LoggerState

Private Sub Class_Initialize()
    Set State = New LoggerState
End Sub

Private Sub ILogger_Prepare()
    State.Prepare
End Sub

Private Sub ILogger_Dispose()
    State.Dispose
End Sub

Private Sub ILogger_WriteMessage(ByVal Message As String)
    Debug.Print Message
End Sub

Private Sub ILogger_WriteCountedMessage(ByVal Message As String)
    State.IncrementCounter
    Debug.Print State.FormatCounter() & ":" & Message
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    Debug.Print State.FormatTimestamp(Label)
End Sub

Private Sub ILogger_WriteStartTimestamp()
    Debug.Print State.FormatStartTimestamp()
End Sub

Private Sub ILogger_WriteEndTimestamp()
    Debug.Print State.FormatEndTimestamp()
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
