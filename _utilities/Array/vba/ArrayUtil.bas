' 配列を1次元配列に変換する
'   非配列・未初期化の動的配列 : 要素1個の1次元配列に包む
'   1次元                     : 添字の開始位置だけ newColBase に変換
'   2次元以上                 : 1次元に展開(RowMajor=Trueで行方向、Falseでメモリ順=列方向)
' 【依存】getArrayRank、rebaseArray(ArrayUtilRebase)

Function get1DArray(aryData As Variant, _
                    Optional newColBase As Long = 1, _
                    Optional RowMajor As Boolean = True) As Variant
    Dim resultAry As Variant
    Dim rank As Long
    Dim sizes() As Long
    Dim strides() As Long
    Dim total As Long
    Dim d As Long
    Dim k As Long
    Dim dest As Long
    Dim remainder As Long
    Dim v As Variant

    rank = getArrayRank(aryData)

    Select Case rank
        Case 0
            ReDim resultAry(newColBase To newColBase)
            If IsObject(aryData) Then
                Set resultAry(newColBase) = aryData
            Else
                resultAry(newColBase) = aryData
            End If
            get1DArray = resultAry

        Case 1
            ' スカラーを渡すと全次元(この場合は1次元)の開始位置になる
            get1DArray = rebaseArray(aryData, newColBase)

        Case Else
            ReDim sizes(1 To rank)

            ' 各次元の要素数と、全体の要素数を求める
            total = 1
            For d = 1 To rank
                sizes(d) = UBound(aryData, d) - LBound(aryData, d) + 1
                total = total * sizes(d)
            Next d

            ReDim resultAry(newColBase To newColBase + total - 1)

            If RowMajor Then
                ' 行方向(最後の添字が最速)での各次元の歩幅
                ReDim strides(1 To rank)
                strides(rank) = 1
                For d = rank - 1 To 1 Step -1
                    strides(d) = strides(d + 1) * sizes(d + 1)
                Next d

                ' For Eachはメモリ順(最初の添字が最速)で要素を返すので、
                ' 取り出し順kを添字に分解し、行方向の位置destに直す
                For Each v In aryData
                    remainder = k
                    dest = 0
                    For d = 1 To rank
                        dest = dest + (remainder Mod sizes(d)) * strides(d)
                        remainder = remainder \ sizes(d)
                    Next d

                    If IsObject(v) Then
                        Set resultAry(newColBase + dest) = v
                    Else
                        resultAry(newColBase + dest) = v
                    End If
                    k = k + 1
                Next v
            Else
                ' メモリ順のまま並べる(dest = k)
                For Each v In aryData
                    If IsObject(v) Then
                        Set resultAry(newColBase + k) = v
                    Else
                        resultAry(newColBase + k) = v
                    End If
                    k = k + 1
                Next v
            End If

            get1DArray = resultAry
    End Select

End Function



'配列の次元数を返す
Function getArrayRank(ByRef aryData As Variant) As Long
    Dim n As Long
    Dim tmp As Long

    On Error Resume Next
    ' VBAの配列は最大60次元
    '非配列・未初期化動的配列の場合はn=1でエラーになり0を返す
    For n = 1 To 60
        Err.Clear
        tmp = LBound(aryData, n)
        If Err.Number <> 0 Then
            getArrayRank = n - 1
            On Error GoTo 0
            Exit Function
        End If
    Next n
    On Error GoTo 0

    getArrayRank = 60
End Function



