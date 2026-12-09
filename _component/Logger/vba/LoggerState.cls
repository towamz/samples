Option Explicit

Private Const DEFAULT_TIMESTAMP_FORMAT As String = "yyyymmdd_hhnnss"
Private Const DEFAULT_START_LABEL As String = "開始時刻"
Private Const DEFAULT_END_LABEL As String = "終了時刻"
Private Const DEFAULT_COUNTER_DIGITS As Long = 3
Private Const DEFAULT_MESSAGE As String = "処理中"
Private Const COUNTER_COUNT As Long = 10

Private Type TLoggerState
    IsPrepared As Boolean
    TimestampFormat As String
    CounterDigits As Long
    Counters(0 To COUNTER_COUNT - 1) As Long
    CounterLabels(0 To COUNTER_COUNT - 1) As String
    CounterMessages(0 To COUNTER_COUNT - 1) As String
    DefaultMessage As String
    StartLabel As String
    EndLabel As String
    StartTimestamp As Date
End Type

Private this As TLoggerState

Private Sub Class_Initialize()
    this.IsPrepared = False
    this.TimestampFormat = DEFAULT_TIMESTAMP_FORMAT
    this.CounterDigits = DEFAULT_COUNTER_DIGITS
    this.DefaultMessage = DEFAULT_MESSAGE
    this.StartLabel = DEFAULT_START_LABEL
    this.EndLabel = DEFAULT_END_LABEL
    this.StartTimestamp = 0
    ResetCounters
End Sub

Public Property Get IsPrepared() As Boolean
    IsPrepared = this.IsPrepared
End Property

Public Property Get TimestampFormat() As String
    TimestampFormat = this.TimestampFormat
End Property

Public Property Let TimestampFormat(ByVal Value As String)
    If Value = "" Then
        this.TimestampFormat = DEFAULT_TIMESTAMP_FORMAT
        Exit Property
    End If

    If Not IsValidTimestampFormat(Value) Then
        Err.Raise vbObjectError + 1001, "LoggerState.TimestampFormat", "TimestampFormatの指定が不正です。"
    End If

    this.TimestampFormat = Value
End Property

Public Property Get StartLabel() As String
    StartLabel = this.StartLabel
End Property

Public Property Let StartLabel(ByVal Value As String)
    If Value = "" Then
        this.StartLabel = DEFAULT_START_LABEL
        Exit Property
    End If

    ValidateLabel Value, "StartLabel"
    this.StartLabel = Value
End Property

Public Property Get EndLabel() As String
    EndLabel = this.EndLabel
End Property

Public Property Let EndLabel(ByVal Value As String)
    If Value = "" Then
        this.EndLabel = DEFAULT_END_LABEL
        Exit Property
    End If

    ValidateLabel Value, "EndLabel"
    this.EndLabel = Value
End Property

Public Property Get CounterDigits() As Long
    CounterDigits = this.CounterDigits
End Property

Public Property Let CounterDigits(ByVal Value As Long)
    If Value = 0 Then
        this.CounterDigits = DEFAULT_COUNTER_DIGITS
        Exit Property
    End If

    If Value < 1 Or Value > 10 Then
        Err.Raise vbObjectError + 1005, "LoggerState.CounterDigits", "CounterDigitsは1から10の範囲で指定してください。"
    End If

    this.CounterDigits = Value
End Property

Public Property Get DefaultMessage() As String
    DefaultMessage = this.DefaultMessage
End Property

Public Property Let DefaultMessage(ByVal Value As String)
    If Value = "" Then
        this.DefaultMessage = DEFAULT_MESSAGE
        Exit Property
    End If

    ValidateLabel Value, "DefaultMessage"
    this.DefaultMessage = Value
End Property

Public Property Get StartTimestamp() As Date
    StartTimestamp = this.StartTimestamp
End Property

Public Sub Prepare()
    If this.IsPrepared Then Exit Sub
    ResetCounters
    this.StartTimestamp = Now
    this.IsPrepared = True
End Sub

Public Sub Dispose(Optional ByVal KeepCounterLabels As Boolean = False, Optional ByVal KeepCounterMessages As Boolean = False)
    ResetCounters

    If Not KeepCounterLabels Then ClearCounterLabels
    If Not KeepCounterMessages Then ClearCounterMessages

    this.IsPrepared = False
    this.StartTimestamp = 0
End Sub

Private Sub ClearCounterLabels()
    Dim i As Long
    For i = 0 To COUNTER_COUNT - 1
        this.CounterLabels(i) = ""
    Next i
End Sub

Private Sub ClearCounterMessages()
    Dim i As Long
    For i = 0 To COUNTER_COUNT - 1
        this.CounterMessages(i) = ""
    Next i
End Sub

Public Sub SetCounterLabelMessage(ByVal CounterIndex As Long, Optional ByVal CounterLabel As Variant, Optional ByVal CounterMessage As Variant)
    Dim labelValue As String
    Dim messageValue As String

    ValidateCounterIndex CounterIndex

    If Not IsMissing(CounterLabel) Then
        labelValue = CStr(CounterLabel)

        If InStr(labelValue, vbCr) > 0 Or InStr(labelValue, vbLf) > 0 Then
            Err.Raise vbObjectError + 1007, "LoggerState.CounterLabel", "CounterLabelに改行を指定できません。"
        End If

        this.CounterLabels(CounterIndex) = labelValue
    End If

    If Not IsMissing(CounterMessage) Then
        messageValue = CStr(CounterMessage)

        If InStr(messageValue, vbCr) > 0 Or InStr(messageValue, vbLf) > 0 Then
            Err.Raise vbObjectError + 1007, "LoggerState.CounterMessage", "CounterMessageに改行を指定できません。"
        End If

        this.CounterMessages(CounterIndex) = messageValue
    End If
End Sub

Public Function GetCounterLabel(ByVal CounterIndex As Long) As String
    ValidateCounterIndex CounterIndex
    GetCounterLabel = this.CounterLabels(CounterIndex)
End Function

Public Function GetCounterMessage(ByVal CounterIndex As Long) As String
    ValidateCounterIndex CounterIndex
    GetCounterMessage = this.CounterMessages(CounterIndex)
End Function

Public Sub IncrementCounter(ByVal CounterIndex As Long)
    ValidateCounterIndex CounterIndex
    this.Counters(CounterIndex) = this.Counters(CounterIndex) + 1
End Sub

Public Function FormatCounter(ByVal CounterIndex As Long) As String
    Dim formatString As String
    Dim counterLabel As String

    ValidateCounterIndex CounterIndex
    formatString = String$(this.CounterDigits, "0")
    counterLabel = GetCounterLabel(CounterIndex)

    If counterLabel = "" Then counterLabel = CStr(CounterIndex)

    FormatCounter = "[" & counterLabel & "]" & Format$(this.Counters(CounterIndex), formatString)
End Function

Public Function FormatTimestamp(ByVal Label As String, Optional ByVal IncludeElapsedTime As Boolean = True) As String
    FormatTimestamp = Label & ":" & Format$(Now, this.TimestampFormat)

    If IncludeElapsedTime Then
        FormatTimestamp = FormatElapsedPrefix() & FormatTimestamp
    End If
End Function

Public Sub ResetCounters()
    Dim i As Long
    For i = 0 To COUNTER_COUNT - 1
        this.Counters(i) = 0
    Next i
End Sub

Public Sub ValidateCounterIndex(ByVal CounterIndex As Long)
    If CounterIndex < 0 Or CounterIndex >= COUNTER_COUNT Then
        Err.Raise vbObjectError + 1006, "LoggerState.CounterIndex", _
                  "CounterIndexは0から" & CStr(COUNTER_COUNT - 1) & "の範囲で指定してください。"
    End If
End Sub

Public Sub ValidateLabel(ByVal Value As String, ByVal PropertyName As String)
    If InStr(Value, vbCr) > 0 Or InStr(Value, vbLf) > 0 Then
        Err.Raise vbObjectError + 1002, "LoggerState." & PropertyName, PropertyName & "に改行を指定できません。"
    End If
End Sub

Public Function IsValidTimestampFormat(ByVal Value As String) As Boolean
    Dim formattedValue As String

    If Len(Value) = 0 Then Exit Function
    If InStr(Value, vbCr) > 0 Or InStr(Value, vbLf) > 0 Then Exit Function

    On Error GoTo InvalidFormat
    formattedValue = Format$(Now, Value)

    IsValidTimestampFormat = True
    Exit Function

InvalidFormat:
    IsValidTimestampFormat = False
End Function

Public Function ResolveMessage(Optional ByVal Message As String = "", Optional ByVal CounterIndex As Long = 0) As String
    Dim counterMessage As String

    If Message <> "" Then
        ResolveMessage = Message
        Exit Function
    End If

    counterMessage = GetCounterMessage(CounterIndex)

    If counterMessage <> "" Then
        ResolveMessage = counterMessage
    Else
        ResolveMessage = this.DefaultMessage
    End If
End Function

Public Function GetElapsedSeconds() As Double
    If Not this.IsPrepared Then
        Err.Raise vbObjectError + 1008, "LoggerState.GetElapsedSeconds", "Prepareを呼び出してから経過時間を取得してください。"
    End If

    GetElapsedSeconds = (CDbl(Now) - CDbl(this.StartTimestamp)) * 86400#
End Function

Public Function FormatElapsedTime() As String
    Dim elapsedSeconds As Double
    Dim hours As Long
    Dim minutes As Long
    Dim seconds As Long

    elapsedSeconds = GetElapsedSeconds()
    hours = Fix(elapsedSeconds / 3600#)
    elapsedSeconds = elapsedSeconds - (hours * 3600#)
    minutes = Fix(elapsedSeconds / 60#)
    seconds = Fix(elapsedSeconds - (minutes * 60#))

    FormatElapsedTime = Right$("0" & CStr(hours), 2) & ":" & _
                        Right$("0" & CStr(minutes), 2) & ":" & _
                        Right$("0" & CStr(seconds), 2)
End Function

Public Function FormatElapsedPrefix() As String
    FormatElapsedPrefix = "[経過時間:" & FormatElapsedTime() & "]"
End Function
