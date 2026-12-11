' ============================================================
' ArrayUtilRebase(5次元まで対応版)
'
' 配列の各次元の開始インデックスを付け替える rebaseArray と、
' その内部で使う、次元数ごとの ReDim・要素書き込みをまとめたモジュール。
'
' 【インポート時の注意】
'   このモジュールは ArrayUtilRebaseRank60 と同じ名前の関数を持つため、
'   同じプロジェクトに両方をインポートすることはできない(名前が衝突する)。
'   どちらか一方だけを選び、モジュール名(オブジェクト名)を
'   「ArrayUtilRebase」に変更してから使うこと。
'     VBEで対象モジュールを選択 → F4(プロパティ) → (オブジェクト名)を変更
'
' 【対応次元数】1～5次元(6次元以上は redimByRank でエラー)
' 【依存】getArrayRank(配列の次元数を返す関数)が別モジュールに必要
'
' VBAでは ReDim の添字の個数と 要素アクセスの添字の個数を
' コード中に直接書く必要があるため、次元数ごとに Select Case で分岐している。
' 対応次元数を増やす場合は、redimByRank・setElement・setElementObj の
' 3つすべてに Case を追加すること(60次元版を元にするのが簡単)。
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
        Case 6: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6))
        Case 7: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                          lb(7) To ub(7))
        Case 8: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                          lb(7) To ub(7), lb(8) To ub(8))
        Case 9: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                          lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9))
        Case 10: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10))
        Case 11: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11))
        Case 12: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12))
        Case 13: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13))
        Case 14: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14))
        Case 15: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15))
        Case 16: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16))
        Case 17: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17))
        Case 18: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18))
        Case 19: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19))
        Case 20: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20))
        Case 21: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21))
        Case 22: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22))
        Case 23: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23))
        Case 24: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24))
        Case 25: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25))
        Case 26: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26))
        Case 27: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27))
        Case 28: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28))
        Case 29: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29))
        Case 30: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30))
        Case 31: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31))
        Case 32: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32))
        Case 33: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33))
        Case 34: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34))
        Case 35: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35))
        Case 36: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36))
        Case 37: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37))
        Case 38: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38))
        Case 39: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39))
        Case 40: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40))
        Case 41: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41))
        Case 42: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42))
        Case 43: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43))
        Case 44: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44))
        Case 45: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45))
        Case 46: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46))
        Case 47: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47))
        Case 48: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48))
        Case 49: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49))
        Case 50: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50))
        Case 51: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51))
        Case 52: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52))
        Case 53: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53))
        Case 54: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54))
        Case 55: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54), _
                           lb(55) To ub(55))
        Case 56: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54), _
                           lb(55) To ub(55), lb(56) To ub(56))
        Case 57: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54), _
                           lb(55) To ub(55), lb(56) To ub(56), lb(57) To ub(57))
        Case 58: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54), _
                           lb(55) To ub(55), lb(56) To ub(56), lb(57) To ub(57), lb(58) To ub(58))
        Case 59: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54), _
                           lb(55) To ub(55), lb(56) To ub(56), lb(57) To ub(57), lb(58) To ub(58), lb(59) To ub(59))
        Case 60: ReDim ary(lb(1) To ub(1), lb(2) To ub(2), lb(3) To ub(3), lb(4) To ub(4), lb(5) To ub(5), lb(6) To ub(6), _
                           lb(7) To ub(7), lb(8) To ub(8), lb(9) To ub(9), lb(10) To ub(10), lb(11) To ub(11), lb(12) To ub(12), _
                           lb(13) To ub(13), lb(14) To ub(14), lb(15) To ub(15), lb(16) To ub(16), lb(17) To ub(17), lb(18) To ub(18), _
                           lb(19) To ub(19), lb(20) To ub(20), lb(21) To ub(21), lb(22) To ub(22), lb(23) To ub(23), lb(24) To ub(24), _
                           lb(25) To ub(25), lb(26) To ub(26), lb(27) To ub(27), lb(28) To ub(28), lb(29) To ub(29), lb(30) To ub(30), _
                           lb(31) To ub(31), lb(32) To ub(32), lb(33) To ub(33), lb(34) To ub(34), lb(35) To ub(35), lb(36) To ub(36), _
                           lb(37) To ub(37), lb(38) To ub(38), lb(39) To ub(39), lb(40) To ub(40), lb(41) To ub(41), lb(42) To ub(42), _
                           lb(43) To ub(43), lb(44) To ub(44), lb(45) To ub(45), lb(46) To ub(46), lb(47) To ub(47), lb(48) To ub(48), _
                           lb(49) To ub(49), lb(50) To ub(50), lb(51) To ub(51), lb(52) To ub(52), lb(53) To ub(53), lb(54) To ub(54), _
                           lb(55) To ub(55), lb(56) To ub(56), lb(57) To ub(57), lb(58) To ub(58), lb(59) To ub(59), lb(60) To ub(60))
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
        Case 6: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6)) = v
        Case 7: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7)) = v
        Case 8: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8)) = v
        Case 9: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9)) = v
        Case 10: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10)) = v
        Case 11: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11)) = v
        Case 12: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12)) = v
        Case 13: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13)) = v
        Case 14: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14)) = v
        Case 15: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15)) = v
        Case 16: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16)) = v
        Case 17: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17)) = v
        Case 18: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18)) = v
        Case 19: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19)) = v
        Case 20: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20)) = v
        Case 21: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21)) = v
        Case 22: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22)) = v
        Case 23: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23)) = v
        Case 24: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24)) = v
        Case 25: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25)) = v
        Case 26: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26)) = v
        Case 27: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27)) = v
        Case 28: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28)) = v
        Case 29: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29)) = v
        Case 30: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30)) = v
        Case 31: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31)) = v
        Case 32: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32)) = v
        Case 33: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33)) = v
        Case 34: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34)) = v
        Case 35: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35)) = v
        Case 36: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36)) = v
        Case 37: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37)) = v
        Case 38: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38)) = v
        Case 39: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39)) = v
        Case 40: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40)) = v
        Case 41: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41)) = v
        Case 42: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42)) = v
        Case 43: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43)) = v
        Case 44: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44)) = v
        Case 45: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45)) = v
        Case 46: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46)) = v
        Case 47: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47)) = v
        Case 48: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48)) = v
        Case 49: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49)) = v
        Case 50: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50)) = v
        Case 51: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51)) = v
        Case 52: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52)) = v
        Case 53: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53)) = v
        Case 54: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54)) = v
        Case 55: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55)) = v
        Case 56: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56)) = v
        Case 57: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57)) = v
        Case 58: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57), idx(58)) = v
        Case 59: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57), idx(58), idx(59)) = v
        Case 60: ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57), idx(58), idx(59), idx(60)) = v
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
        Case 6: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6)) = v
        Case 7: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7)) = v
        Case 8: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8)) = v
        Case 9: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9)) = v
        Case 10: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10)) = v
        Case 11: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11)) = v
        Case 12: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12)) = v
        Case 13: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13)) = v
        Case 14: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14)) = v
        Case 15: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15)) = v
        Case 16: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16)) = v
        Case 17: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17)) = v
        Case 18: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18)) = v
        Case 19: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19)) = v
        Case 20: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20)) = v
        Case 21: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21)) = v
        Case 22: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22)) = v
        Case 23: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23)) = v
        Case 24: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24)) = v
        Case 25: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25)) = v
        Case 26: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26)) = v
        Case 27: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27)) = v
        Case 28: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28)) = v
        Case 29: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29)) = v
        Case 30: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30)) = v
        Case 31: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31)) = v
        Case 32: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32)) = v
        Case 33: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33)) = v
        Case 34: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34)) = v
        Case 35: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35)) = v
        Case 36: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36)) = v
        Case 37: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37)) = v
        Case 38: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38)) = v
        Case 39: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39)) = v
        Case 40: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40)) = v
        Case 41: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41)) = v
        Case 42: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42)) = v
        Case 43: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43)) = v
        Case 44: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44)) = v
        Case 45: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45)) = v
        Case 46: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46)) = v
        Case 47: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47)) = v
        Case 48: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48)) = v
        Case 49: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49)) = v
        Case 50: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50)) = v
        Case 51: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51)) = v
        Case 52: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52)) = v
        Case 53: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53)) = v
        Case 54: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54)) = v
        Case 55: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55)) = v
        Case 56: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56)) = v
        Case 57: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57)) = v
        Case 58: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57), idx(58)) = v
        Case 59: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57), idx(58), idx(59)) = v
        Case 60: Set ary(idx(1), idx(2), idx(3), idx(4), idx(5), idx(6), idx(7), idx(8), idx(9), idx(10), idx(11), idx(12), idx(13), idx(14), idx(15), idx(16), idx(17), idx(18), idx(19), idx(20), idx(21), idx(22), idx(23), idx(24), idx(25), idx(26), idx(27), idx(28), idx(29), idx(30), idx(31), idx(32), idx(33), idx(34), idx(35), idx(36), idx(37), idx(38), idx(39), idx(40), idx(41), idx(42), idx(43), idx(44), idx(45), idx(46), idx(47), idx(48), idx(49), idx(50), idx(51), idx(52), idx(53), idx(54), idx(55), idx(56), idx(57), idx(58), idx(59), idx(60)) = v
        Case Else
            Err.Raise vbObjectError + 1, "setElementObj", "未対応の次元数です: " & UBound(idx)
    End Select
End Sub


