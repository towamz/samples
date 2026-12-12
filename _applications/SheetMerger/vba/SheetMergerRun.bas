Attribute VB_Name = "SheetMergerRun"
Option Explicit

'SheetMerger の使い方のサンプル
'このブックと同じフォルダ(vba)にあるSheetMerger.clsを、インポートして使う。
'sample-dataフォルダは、このブックのフォルダの1つ上にある前提(..\sample-data)。

'フォルダを検索して、各ブックのシートを1つのブックにまとめる
Sub RunSheetMerger()
    Dim SMR As New SheetMerger

    SMR.TargetFolderPath = "..\sample-data"     'このブックのフォルダからの相対パス
    SMR.FilePattern = "*.xlsx"
    SMR.WsDataName = "mergeDataSample"
    SMR.WbMergePath = "mergeBookSample.xlsx"    'このブックと同じフォルダに作成する
    SMR.MergeSheets
End Sub

'ファイルのパスを直接指定して、まとめる
Sub RunSheetMergerFromPaths()
    Dim SMR As New SheetMerger
    Dim paths As New Collection

    '実際のファイルのフルパスに書き換えて実行する
    paths.Add "C:\work\sample-data\book1.xlsx"
    paths.Add "C:\work\sample-data\book2.xlsx"

    Set SMR.TargetFilePathsCollection = paths    'CollectionはSetで代入する
    SMR.WsDataName = "mergeDataSample"
    SMR.WbMergePath = "mergeBookSample.xlsx"
    SMR.MergeSheets
End Sub
