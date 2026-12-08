Option Explicit

Implements ILogger

Private Const DEFAULT_TIMESTAMP_FORMAT As String = "yyyymmdd_hhnnss"
Private Const DEFAULT_START_LABEL As String = "開始時刻"
Private Const DEFAULT_END_LABEL As String = "終了時刻"

Private Type TSheetLogger
    IsPrepared As Boolean
    TargetWorksheet As Worksheet
    NextRow As Long
    TimestampFormat As String
    StartLabel As String
    EndLabel As String
End Type

Private this As TSheetLogger

Private Sub Class_Initialize()
    this.IsPrepared = False
    this.NextRow = 1
    this.TimestampFormat = DEFAULT_TIMESTAMP_FORMAT
    this.StartLabel = DEFAULT_START_LABEL
    this.EndLabel = DEFAULT_END_LABEL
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

Public Property Get TimestampFormat() As String
    TimestampFormat = this.TimestampFormat
End Property

Public Property Let TimestampFormat(ByVal Value As String)
    If Value = "" Then
        this.TimestampFormat = DEFAULT_TIMESTAMP_FORMAT
        Exit Property
    End If

    If Not IsValidTimestampFormat(Value) Then
        Err.Raise vbObjectError + 1001, _
                  "SheetLogger.TimestampFormat", _
                  "TimestampFormatの指定が不正です。"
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

Public Sub Prepare()
    ILogger_Prepare
End Sub

Public Sub Dispose()
    ILogger_Dispose
End Sub

Public Sub WriteMessage(ByVal Message As String)
    ILogger_WriteMessage Message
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

Private Sub ValidateLabel(ByVal Value As String, ByVal PropertyName As String)
    If InStr(Value, vbCr) > 0 Or InStr(Value, vbLf) > 0 Then
        Err.Raise vbObjectError + 1002, _
                  "SheetLogger." & PropertyName, _
                  PropertyName & "に改行を指定できません。"
    End If
End Sub

Private Function IsValidTimestampFormat(ByVal Value As String) As Boolean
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

Private Sub EnsurePrepared()
    If Not this.IsPrepared Then
        Err.Raise vbObjectError + 1003, _
                  "SheetLogger", _
                  "Prepareを呼び出してからログを出力してください。"
    End If
End Sub

Private Sub ILogger_Prepare()
    If this.IsPrepared Then Exit Sub

    If this.TargetWorksheet Is Nothing Then
        Err.Raise vbObjectError + 1004, _
                  "SheetLogger.Prepare", _
                  "TargetWorksheetが設定されていません。"
    End If

    With this.TargetWorksheet
        If Len(.Cells(.Rows.Count, 1).End(-4162).Text) = 0 Then
            this.NextRow = 1
        Else
            this.NextRow = .Cells(.Rows.Count, 1).End(-4162).Row + 1
        End If
    End With

    this.IsPrepared = True
End Sub

Private Sub ILogger_Dispose()
    If Not this.IsPrepared Then
        Set this.TargetWorksheet = Nothing
        this.NextRow = 0
        Exit Sub
    End If

    Set this.TargetWorksheet = Nothing
    this.NextRow = 0
    this.IsPrepared = False
End Sub

Private Sub ILogger_WriteMessage(ByVal Message As String)
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = Message
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteTimestamp(ByVal Label As String)
    EnsurePrepared
    this.TargetWorksheet.Cells(this.NextRow, 1).Value = Label & ":" & Format$(Now, this.TimestampFormat)
    this.NextRow = this.NextRow + 1
End Sub

Private Sub ILogger_WriteStartTimestamp()
    ILogger_WriteTimestamp this.StartLabel
End Sub

Private Sub ILogger_WriteEndTimestamp()
    ILogger_WriteTimestamp this.EndLabel
End Sub

Private Property Get ILogger_TimestampFormat() As String
    ILogger_TimestampFormat = this.TimestampFormat
End Property

Private Property Let ILogger_TimestampFormat(ByVal Value As String)
    Me.TimestampFormat = Value
End Property

Private Property Get ILogger_StartLabel() As String
    ILogger_StartLabel = this.StartLabel
End Property

Private Property Let ILogger_StartLabel(ByVal Value As String)
    Me.StartLabel = Value
End Property

Private Property Get ILogger_EndLabel() As String
    ILogger_EndLabel = this.EndLabel
End Property

Private Property Let ILogger_EndLabel(ByVal Value As String)
    Me.EndLabel = Value
End Property
