Option Explicit

Private Const TIMESTAMP_FORMAT As String = "yyyymmdd_hhnnss"
Private Const START_LABEL As String = "開始時刻"
Private Const END_LABEL As String = "終了時刻"
Private Const COUNTER_DIGITS As Long = 3

Private Type TLoggerState
    IsPrepared As Boolean
    Counter As Long
End Type

Private this As TLoggerState

Private Sub Class_Initialize()
    this.IsPrepared = False
    ResetCounter
End Sub

Public Property Get IsPrepared() As Boolean
    IsPrepared = this.IsPrepared
End Property

Public Sub Prepare()
    If this.IsPrepared Then Exit Sub
    ResetCounter
    this.IsPrepared = True
End Sub

Public Sub Dispose()
    ResetCounter
    this.IsPrepared = False
End Sub

Public Sub IncrementCounter()
    this.Counter = this.Counter + 1
End Sub

Public Function FormatCounter() As String
    FormatCounter = "[0]" & Format$(this.Counter, String$(COUNTER_DIGITS, "0"))
End Function

Public Function FormatTimestamp(ByVal Label As String) As String
    FormatTimestamp = Label & ":" & Format$(Now, TIMESTAMP_FORMAT)
End Function

Public Function FormatStartTimestamp() As String
    FormatStartTimestamp = FormatTimestamp(START_LABEL)
End Function

Public Function FormatEndTimestamp() As String
    FormatEndTimestamp = FormatTimestamp(END_LABEL)
End Function

Public Sub ResetCounter()
    this.Counter = 0
End Sub
