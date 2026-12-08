Option Explicit

' Logger implementations must implement this interface.
Public Sub Prepare()
End Sub

Public Sub Dispose()
End Sub

Public Sub WriteMessage(ByVal Message As String)
End Sub

Public Sub WriteTimestamp(ByVal Label As String)
End Sub

Public Sub WriteStartTimestamp()
End Sub

Public Sub WriteEndTimestamp()
End Sub

Public Property Get TimestampFormat() As String
End Property

Public Property Let TimestampFormat(ByVal Value As String)
End Property

Public Property Get StartLabel() As String
End Property

Public Property Let StartLabel(ByVal Value As String)
End Property

Public Property Get EndLabel() As String
End Property

Public Property Let EndLabel(ByVal Value As String)
End Property
