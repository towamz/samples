Attribute VB_Name = "BookMergerRun"
Option Explicit

'BookMerger の使い方のサンプル
'このブックと同じフォルダ(vba)にあるBookMerger.clsを、インポートして使う。
'sample-dataフォルダは、このブックのフォルダの1つ上にある前提(..\sample-data)。

'フォルダを検索して、各ブックのシートを1つのブックにまとめる
Sub RunBookMerger()
    Dim BMR As New BookMerger

    BMR.TargetFolderPath = "..\sample-data"     'このブックのフォルダからの相対パス
    BMR.FilePattern = "*.xlsx"
    BMR.WsDataName = "mergeDataSample"
    BMR.WbMergePath = "mergeBookSample.xlsx"    'このブックと同じフォルダに作成する
    BMR.MergeSheets
End Sub

'ファイルのパスを直接指定して、まとめる
Sub RunBookMergerFromPaths()
    Dim BMR As New BookMerger
    Dim paths As New Collection

    '実際のファイルのフルパスに書き換えて実行する
    paths.Add "C:\work\sample-data\book1.xlsx"
    paths.Add "C:\work\sample-data\book2.xlsx"

    Set BMR.TargetFilePathsCollection = paths    'CollectionはSetで代入する
    BMR.WsDataName = "mergeDataSample"
    BMR.WbMergePath = "mergeBookSample.xlsx"
    BMR.MergeSheets
End Sub
