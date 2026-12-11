' ============================================================
' ArrayUtilRebase(60次元まで対応版)
'
' 配列の各次元の開始インデックスを付け替える rebaseArray と、
' その内部で使う、次元数ごとの ReDim・要素書き込みをまとめたモジュール。
'
' 【インポート時の注意】
'   このモジュールは ArrayUtilRebaseRank5 と同じ名前の関数を持つため、
'   同じプロジェクトに両方をインポートすることはできない(名前が衝突する)。
'   どちらか一方だけを選び、モジュール名(オブジェクト名)を
'   「ArrayUtilRebase」に変更してから使うこと。
'     VBEで対象モジュールを選択 → F4(プロパティ) → (オブジェクト名)を変更
'
' 【対応次元数】1～60次元(VBAの配列の上限まで)
' 【依存】getArrayRank(配列の次元数を返す関数)が別モジュールに必要
'
' VBAでは ReDim の添字の個数と 要素アクセスの添字の個数を
' コード中に直接書く必要があるため、次元数ごとに Select Case で分岐している。
' redimByRank・setElement・setElementObj は規則的な自動生成コードなので、
' 手で編集せず、変更が必要なら生成し直すこと。
' ============================================================

' aryData の各次元の開始インデックスを newBase に付け替えた配列を返す
'   newBase = Array(2)    ... 1次元の開始を2に
'   newBase = Array(0, 0) ... 2次元の開始をそれぞれ0に
'   newBase = 1           ... スカラーの場合は全次元を1に

Function rebaseArray(aryData As Variant, newBase As Variant) As Variant
    Dim rank As Long
    Dim d As Long
    Dim k As Long
    Dim remainder As Long
    Dim sameBase As Boolean
    Dim sizes() As Long
    Dim nb() As Long        ' 各次元の新しい開始位置
    Dim lb() As Long
    Dim ub() As Long
    Dim idx() As Long
    Dim resultAry As Variant
    Dim v As Variant

    rank = getArrayRank(aryData)
    If rank = 0 Then
        Err.Raise vbObjectError + 1, "rebaseArray", "配列を指定してください"
    End If

    ReDim sizes(1 To rank)
    ReDim nb(1 To rank)
    ReDim lb(1 To rank)
    ReDim ub(1 To rank)
    ReDim idx(1 To rank)

    ' newBase を各次元の開始位置に展開
    If IsArray(newBase) Then
        If getArrayRank(newBase) <> 1 Then
            Err.Raise vbObjectError + 2, "rebaseArray", "newBaseは1次元配列で指定してください"
        End If
        If UBound(newBase) - LBound(newBase) + 1 <> rank Then
            Err.Raise vbObjectError + 3, "rebaseArray", "newBaseの要素数が次元数(" & rank & ")と一致しません"
        End If
        For d = 1 To rank
            nb(d) = newBase(LBound(newBase) + d - 1)
        Next d
    Else
        For d = 1 To rank
            nb(d) = newBase
        Next d
    End If

    ' 各次元の要素数と新しい範囲
    sameBase = True
    For d = 1 To rank
        sizes(d) = UBound(aryData, d) - LBound(aryData, d) + 1
        If sizes(d) <= 0 Then
            Err.Raise vbObjectError + 4, "rebaseArray", "要素数が0の次元があります(次元" & d & ")"
        End If
        If LBound(aryData, d) <> nb(d) Then sameBase = False
        lb(d) = nb(d)
        ub(d) = nb(d) + sizes(d) - 1
    Next d

    'インデックス開始が同じであれば引数をそのまま返す
    If sameBase Then
        rebaseArray = aryData
        Exit Function
    End If

    redimByRank resultAry, lb, ub

    ' For Eachはメモリ順(最初の添字が最速)で要素を返す。
    ' 出力も同じ形なので、取り出し順kを各次元のオフセットに分解して、そのまま書き込む
    For Each v In aryData
        remainder = k
        For d = 1 To rank
            idx(d) = lb(d) + (remainder Mod sizes(d))
            remainder = remainder \ sizes(d)
        Next d

        If IsObject(v) Then
            setElementObj resultAry, idx, v
        Else
            setElement resultAry, idx, v
        End If
        k = k + 1
    Next v

    rebaseArray = resultAry
End Function


' ary を、各次元の範囲 lb(d) To ub(d) の配列として確保する
' lb / ub は 1 始まりの配列で、次元数 = UBound(lb)
Public Sub redimByRank(ByRef ary As Variant, ByRef lb() As Long, ByRef ub() As Long)
    Select Case UBound(lb)
        Case 1: ReDim ary(lb(1) To ub(1))
        Case 2: ReDim ary(lb(1) To ub(1), lb(2) To ub(2))
        Case 3: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3))
        Case 4: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4))
        Case 5: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5))
        Case Else
            Err.Raise vbObjectError + 1, "redimByRank", "未対応の次元数です: " & UBound(lb)
    End Select
End Sub

' ary の要素 (idx(1), idx(2), ...) に値 v を代入する
Public Sub setElement(ByRef ary As Variant, ByRef idx() As Long, ByRef v As Variant)
    Select Case UBound(idx)
        Case 1: ary(idx(1)) = v
        Case 2: ary(idx(1), idx(2)) = v
        Case 3: ary(idx(1), idx(2), idx(3)) = v
        Case 4: ary(idx(1), idx(2), idx(3), idx(4)) = v
        Case 5: ary(idx(1), idx(2), idx(3), idx(4), idx(5)) = v
        Case Else
            Err.Raise vbObjectError + 1, "setElement", "未対応の次元数です: " & UBound(idx)
    End Select
End Sub

' ary の要素 (idx(1), idx(2), ...) にオブジェクト v を Set する
Public Sub setElementObj(ByRef ary As Variant, ByRef idx() As Long, ByRef v As Variant)
    Select Case UBound(idx)
        Case 1: Set ary(idx(1)) = v
        Case 2: Set ary(idx(1), idx(2)) = v
        Case 3: Set ary(idx(1), idx(2), idx(3)) = v
        Case 4: Set ary(idx(1), idx(2), idx(3), idx(4)) = v
        Case 5: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5)) = v
        Case Else
            Err.Raise vbObjectError + 1, "setElementObj", "未対応の次元数です: " & UBound(idx)
    End Select
End Sub


