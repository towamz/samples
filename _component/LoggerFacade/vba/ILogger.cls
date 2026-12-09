Option Explicit

' Logger implementations must implement this interface.
Public Sub Prepare()
End Sub

Public Sub Dispose()
End Sub

Public Sub WriteMessage(ByVal Message As String)
End Sub

Public Sub WriteCountedMessage(ByVal Message As String)
End Sub

Public Sub WriteTimestamp(ByVal Label As String)
End Sub

Public Sub WriteStartTimestamp()
End Sub

Public Sub WriteEndTimestamp()
End Sub
