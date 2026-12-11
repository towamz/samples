Option Explicit

' ============================================================
' RandomPicker
'
' 1次元配列のスカラー要素から、ランダムに値(または位置)を返すクラス。
' 対応する要素は、数値・文字列・Boolean・日付です。
'
' 【設定】
'   AllowElementDuplicate : 同じ位置の要素を繰り返し返してよいか(既定 True)
'   AllowValueDuplicate   : 同じ値を繰り返し返してよいか(既定 True)
'   AutoReset             : 非復元で使い切ったとき、自動で Reset して続けるか(既定 False)
'
' 【抽選モード】(2つの設定から自動で決まる)
'   Element=True,  Value=True   → 復元抽出(毎回独立に抽選)
'   Element=False, Value=True   → 要素単位の非復元(同じ位置は1周に1回)
'   Value=False(Elementは無視)  → 値単位の非復元(同じ値は1周に1回)
'
' 【値の比較】Scripting.Dictionary の既定(大文字小文字を区別、1 と "1" は別)
' ============================================================

Private Const ERR_INVALID_SOURCE As Long = vbObjectError + 1000
Private Const ERR_NOT_INITIALIZED As Long = vbObjectError + 1001
Private Const ERR_EXHAUSTED As Long = vbObjectError + 1002
Private Const ERR_INVALID_COUNT As Long = vbObjectError + 1003
Private Const ERR_UNSUPPORTED_VALUE As Long = vbObjectError + 1004
Private Const ERR_NOT_PICKED As Long = vbObjectError + 1005

Private Type TRandomPicker
    Items As Variant                ' 渡された配列の複製(元の添字のまま)
    Base As Long                    ' Items の LBound
    Count As Long                   ' 渡された要素数
    IndexPool() As Long             ' 位置(1始まり)のプール。先頭 Remaining 個が抽選対象
    Remaining As Long               ' 非復元での残り件数
    DupCount As Long                ' 値単位のとき、重複として末尾に寄せた件数
    AllowElementDuplicate As Boolean
    AllowValueDuplicate As Boolean
    AutoReset As Boolean
    PreviousIndex As Long           ' 最後に抽選した配列添字
    ' 現在の抽選モード(ApplySettings だけが更新する)
    '   0 = 復元抽出(毎回独立に抽選)
    '   1 = 要素単位の非復元(同じ位置は1周に1回。同じ値の別の位置は出る)
    '   2 = 値単位の非復元(同じ値は1周に1回)
    PickMode As Long
End Type

Private this As TRandomPicker

Private Sub Class_Initialize()
    Randomize
    this.AllowElementDuplicate = True
    this.AllowValueDuplicate = True
    this.PreviousIndex = -1
    ApplySettings
End Sub

'==================== プロパティ ====================

' 渡された要素の総数(値単位のときも、重複を含めた件数)
Public Property Get Count() As Long
    Count = this.Count
End Property

' 抽選できる残り件数(復元抽出のときは Count と同じ)
Public Property Get Remaining() As Long
    If this.PickMode = 0 Then
        Remaining = this.Count
    Else
        Remaining = this.Remaining
    End If
End Property

Public Property Get AllowElementDuplicate() As Boolean
    AllowElementDuplicate = this.AllowElementDuplicate
End Property

Public Property Let AllowElementDuplicate(ByVal Value As Boolean)
    this.AllowElementDuplicate = Value
    ApplySettings
End Property

Public Property Get AllowValueDuplicate() As Boolean
    AllowValueDuplicate = this.AllowValueDuplicate
End Property

Public Property Let AllowValueDuplicate(ByVal Value As Boolean)
    this.AllowValueDuplicate = Value
    ApplySettings
End Property

' 最後に抽選した配列添字。未抽選なら専用エラーを返す。
Public Property Get PreviousIndex() As Long
    If this.Count = 0 Then
        Err.Raise ERR_NOT_INITIALIZED, "RandomPicker", "SetItemsで要素を設定してください。"
    End If

    If this.PreviousIndex < this.Base Then
        Err.Raise ERR_NOT_PICKED, "RandomPicker", "まだ抽選されていません。"
    End If

    PreviousIndex = this.PreviousIndex
End Property

' 非復元で使い切ったとき、自動で Reset して続けるか(復元抽出では機能しない)
Public Property Get AutoReset() As Boolean
    AutoReset = this.AutoReset
End Property

Public Property Let AutoReset(ByVal Value As Boolean)
    this.AutoReset = Value
End Property

'==================== 公開メソッド ====================

' 1次元配列を設定する(複製して保持するので、元の配列を後で変更しても影響しない)
Public Sub SetItems(ByVal Items As Variant)
    Dim dummy As Long
    Dim isMultiDim As Boolean
    Dim hasBounds As Boolean
    Dim lb As Long
    Dim ub As Long

    If Not IsArray(Items) Then
        Err.Raise ERR_INVALID_SOURCE, "RandomPicker", "1次元配列を指定してください。"
    End If

    On Error Resume Next
    dummy = UBound(Items, 2)
    isMultiDim = (Err.Number = 0)
    Err.Clear
    lb = LBound(Items)
    ub = UBound(Items)
    hasBounds = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    If isMultiDim Then
        Err.Raise ERR_INVALID_SOURCE, "RandomPicker", "1次元配列のみ対応しています。"
    End If
    If Not hasBounds Or ub < lb Then
        Err.Raise ERR_INVALID_SOURCE, "RandomPicker", "要素が空です。"
    End If

    ' 状態を変える前に、オブジェクト・配列・特殊値を検査する
    ValidateScalarItems Items, lb, ub - lb + 1

    this.Items = Items
    this.Base = lb
    this.Count = ub - lb + 1
    this.PreviousIndex = lb - 1
    ApplySettings
End Sub

' 非復元抽出の状態を最初に戻す
Public Sub Reset()
    this.Remaining = this.Count - this.DupCount
End Sub

' 値を1つ返す
Public Function Pick() As Variant
    EnsureReady
    Pick = this.Items(NextIndex())
End Function

' 指定件数を、1次元配列(1始まり)で返す
' 非復元で残り件数を超える場合:
'   AutoReset = True  → 使い切った時点で Reset して続行(周回をまたぐので同じ要素が2回出ることがある)
'   AutoReset = False → 何も抽選せずエラー
Public Function PickMany(ByVal PickCount As Long) As Variant
    EnsureReady

    If PickCount < 1 Then
        Err.Raise ERR_INVALID_COUNT, "RandomPicker", "件数は1以上を指定してください。"
    End If

    If this.PickMode <> 0 And Not this.AutoReset Then
        If PickCount > this.Remaining Then
            Err.Raise ERR_EXHAUSTED, "RandomPicker", _
                "残り件数(" & this.Remaining & ")を超えています。Resetで戻せます。"
        End If
    End If

    Dim result() As Variant
    Dim i As Long
    ReDim result(1 To PickCount)

    For i = 1 To PickCount
        result(i) = this.Items(NextIndex())
    Next i

    PickMany = result
End Function

'==================== 内部処理 ====================

Private Sub EnsureReady()
    If this.Count = 0 Then
        Err.Raise ERR_NOT_INITIALIZED, "RandomPicker", "SetItemsで要素を設定してください。"
    End If
End Sub

' モードの決定(判定はここだけ)と、プールの再構築
Private Sub ApplySettings()
    If Not this.AllowValueDuplicate Then
        this.PickMode = 2
    ElseIf this.AllowElementDuplicate Then
        this.PickMode = 0
    Else
        this.PickMode = 1
    End If

    BuildPool
    Reset
End Sub

' 位置のプールを作る
'   モード 0,1 : 1〜Count をそのまま並べる
'   モード 2   : 初出の値の位置を先頭側、2回目以降の位置を末尾側に置く
Private Sub BuildPool()
    Dim i As Long
    Dim front As Long
    Dim back As Long
    Dim seen As Object
    Dim v As Variant

    this.DupCount = 0
    If this.Count = 0 Then Exit Sub

    ReDim this.IndexPool(1 To this.Count)

    Select Case this.PickMode
        Case 2
            Set seen = CreateObject("Scripting.Dictionary")
            back = this.Count + 1

            For i = 1 To this.Count
                v = this.Items(this.Base + i - 1)
                If seen.Exists(v) Then
                    back = back - 1
                    this.IndexPool(back) = i
                    this.DupCount = this.DupCount + 1
                Else
                    seen.Add v, True
                    front = front + 1
                    this.IndexPool(front) = i
                End If
            Next i

        Case Else
            For i = 1 To this.Count
                this.IndexPool(i) = i
            Next i
    End Select
End Sub

' 次に抽選する実添字を決める
Private Function NextIndex() As Long
    Dim pos As Long
    Dim picked As Long

    Select Case this.PickMode
        Case 0  ' 復元抽出
            picked = Int(Rnd * this.Count) + 1
            NextIndex = this.Base + picked - 1

        Case 1, 2  ' 非復元(要素単位・値単位。違いは Remaining の初期値だけ)
            If this.Remaining = 0 Then
                If Not this.AutoReset Then
                    Err.Raise ERR_EXHAUSTED, "RandomPicker", _
                        "すべて抽選済みです。Resetで戻せます。"
                End If
                Reset
            End If

            pos = Int(Rnd * this.Remaining) + 1
            picked = this.IndexPool(pos)

            ' 選ばれた位置を、抽選範囲の末尾と交換して、範囲から外す
            this.IndexPool(pos) = this.IndexPool(this.Remaining)
            this.IndexPool(this.Remaining) = picked
            this.Remaining = this.Remaining - 1

            NextIndex = this.Base + picked - 1
    End Select

    this.PreviousIndex = NextIndex
End Function

' Variant の中身がスカラー値か判定する
Private Function IsScalar(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, _
             vbBoolean, vbDate, vbString
            IsScalar = True
        Case Else
            IsScalar = False
    End Select
End Function

' 配列要素をスカラー値として検査する
Private Sub ValidateScalarItems(ByRef arr As Variant, ByVal lb As Long, ByVal n As Long)
    Dim i As Long

    For i = lb To lb + n - 1
        If Not IsScalar(arr(i)) Then
            Err.Raise ERR_UNSUPPORTED_VALUE, "RandomPicker", _
                "オブジェクト・配列・Empty・Null・その他の特殊値には対応していません。"
        End If
    Next i
End Sub

