Option Explicit

' Logger implementations must implement this interface.
Public Sub Prepare()
End Sub

Public Sub Dispose(Optional ByVal KeepCounterLabels As Boolean = False, Optional ByVal KeepCounterMessages As Boolean = False)
End Sub

Public Sub WriteMessage(ByVal Message As String)
End Sub

Public Sub WriteCountedMessage(Optional ByVal Message As String = "", Optional ByVal CounterIndex As Long = 0)
End Sub

Public Sub WriteTimestamp(ByVal Label As String)
End Sub

Public Sub WriteStartTimestamp()
End Sub

Public Sub WriteEndTimestamp()
End Sub

Public Sub SetCounterLabelMessage(ByVal CounterIndex As Long, Optional ByVal CounterLabel As Variant, Optional ByVal CounterMessage As Variant)
End Sub

Public Function GetCounterLabel(ByVal CounterIndex As Long) As String
End Function

Public Function GetCounterMessage(ByVal CounterIndex As Long) As String
End Function

Public Property Get DefaultMessage() As String
End Property

Public Property Let DefaultMessage(ByVal Value As String)
End Property

Public Property Get TimestampFormat() As String
End Property

Public Property Let TimestampFormat(ByVal Value As String)
End Property

Public Property Get CounterDigits() As Long
End Property

Public Property Let CounterDigits(ByVal Value As Long)
End Property

Public Property Get StartLabel() As String
End Property

Public Property Let StartLabel(ByVal Value As String)
End Property

Public Property Get EndLabel() As String
End Property

Public Property Let EndLabel(ByVal Value As String)
End Property

Public Property Get StartTimestamp() As Date
End Property

Public Function GetElapsedSeconds() As Double
End Function

Public Function FormatElapsedTime() As String
End Function
