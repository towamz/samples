Attribute VB_Name = "RangeMergerRun"
Option Explicit

'RangeMerger の使い方のサンプル
'このブックと同じフォルダ(vba)にあるRangeMerger.clsを、インポートして使う。

Sub RunRangeMerger()
    Dim RMR As New RangeMerger

    RMR.TargetFolderPath = "..\sample-data"
    RMR.FilePattern = "*.xlsx"
    RMR.SourceSheetName = "報告"
    RMR.CopyRangeAddress = "C3:F100"
    RMR.WbMergePath = "merged.xlsx"
    RMR.MergeSheetName = "Merged"
    RMR.AddWbName = True
    RMR.MergeRanges
End Sub

Sub RunRangeMergerFromPaths()
    Dim RMR As New RangeMerger
    Dim paths As New Collection

    paths.Add "C:\work\sample-data\book1.xlsx"
    paths.Add "C:\work\sample-data\book2.xlsx"

    Set RMR.TargetFilePathsCollection = paths
    RMR.SourceSheetName = "報告"
    RMR.CopyRangeAddress = "C3:F100"
    RMR.MergeSheetName = "Merged"
    RMR.AddWbName = False
    RMR.MergeRanges
End Sub
