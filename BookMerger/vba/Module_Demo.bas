Attribute VB_Name = "Module_Demo"
Option Explicit

'BookMerger の使い方のサンプル
'このブックと同じフォルダ(vba)にあるBookMerger.clsを、インポートして使う。
'sample-dataフォルダは、このブックのフォルダの1つ上にある前提(..\sample-data)。

'フォルダを検索して、各ブックのシートを1つのブックにまとめる
Sub Demo()
    Dim BM As New BookMerger

    BM.TargetFolderPath = "..\sample-data"     'このブックのフォルダからの相対パス
    BM.FilePattern = "*.xlsx"
    BM.WsDataName = "mergeDataSample"
    BM.WbMergePath = "mergeBookSample.xlsx"    'このブックと同じフォルダに作成する
    BM.MergeSheets
End Sub

'ファイルのパスを直接指定して、まとめる
Sub Demo_Paths()
    Dim BM As New BookMerger
    Dim paths As New Collection

    '実際のファイルのフルパスに書き換えて実行する
    paths.Add "C:\work\sample-data\book1.xlsx"
    paths.Add "C:\work\sample-data\book2.xlsx"

    Set BM.TargetFilePathsCollection = paths    'CollectionはSetで代入する
    BM.WsDataName = "mergeDataSample"
    BM.WbMergePath = "mergeBookSample.xlsx"
    BM.MergeSheets
End Sub
