# SheetMerger（VBA版）

複数のExcelブックに分散した指定シートを、Excel VBAで1つのブックにまとめます。

仕様の全体は[共通のREADME](../README.md)を参照してください。以下はVBA版のセットアップと使い方です。

## 動作環境

- Windows版Microsoft Excel（デスクトップ版）
- マクロを有効にした`.xlsm`ブック
- Excelのファイル検索に`Scripting.FileSystemObject`を使用
- 動作確認後、確認したExcelバージョンを記載します

実行例とサンプルデータの詳細は下記の使い方を参照してください。

## 入手方法

### ソースから試す場合

1. このリポジトリをダウンロードするか、クローンします。
2. `SheetMerger/vba/` の `SheetMerger.cls` をExcelのVBEへインポートします。
3. 同フォルダの `SheetMergerRun.bas` をインポートします。
4. `SheetMergerRun` の `RunSheetMerger` を実行します。

デモ用ブックを作成する場合は、インポート先のブックをマクロ有効ブック(`.xlsm`)として保存してください。

### 自分のブックに取り込む場合

1. VBE（`Alt + F11`）を開きます。
2. 「ファイル」→「ファイルのインポート」で、`SheetMerger.cls` を取り込みます。
3. 必要に応じて `SheetMergerRun.bas` もインポートします。

ソースファイルの文字コードはShift-JIS（VBEの標準）です。テキストエディタで開く場合は文字コードを指定してください。

## 使い方

```vba
Sub RunSheetMerger()
    Dim SMR As New SheetMerger

    SMR.TargetFolderPath = "..\sample-data"    'このブックのフォルダからの相対パス
    SMR.FilePattern = "*.xlsx"
    SMR.WsDataName = "データ"
    SMR.WbMergePath = "取りまとめ.xlsx"         'このブックと同じフォルダに作成する
    SMR.MergeSheets
End Sub
```

`sample-data` の各ブックにある `データ` シートが、`取りまとめ.xlsx` にコピーされます。シート名は、元のブック名です。

`WbMergePath` を省略すると、このマクロを実行しているブックの末尾に、シートが追加されます。この場合は、**このブック自身が上書き保存されます**。

### ファイルを直接指定する場合

フォルダを検索する代わりに、フルパスを入れた `Collection` を渡せます。

```vba
Sub RunSheetMergerFromPaths()
    Dim SMR As New SheetMerger
    Dim paths As New Collection

    paths.Add "C:\work\data\売上_東京.xlsx"
    paths.Add "C:\work\data\売上_大阪.xlsx"

    Set SMR.TargetFilePathsCollection = paths    'Collectionは Set で代入する
    SMR.WsDataName = "データ"
    SMR.MergeSheets
End Sub
```

## 設定の一覧

| プロパティ | 型 | 必須 | 説明 |
|---|---|---|---|
| `TargetFolderPath` | String | どちらか一方 | 検索するフォルダ。相対パスは、このブックのフォルダが基準。空文字を代入すると、指定を解除する |
| `TargetFilePathsCollection` | Collection | どちらか一方 | 対象ファイルのフルパスを入れた Collection。`Set` で代入する。`Nothing` を代入すると、指定を解除する |
| `FilePattern` | String | 任意(既定: `*.xlsx`) | ファイル名のワイルドカード。`TargetFolderPath` を指定したときだけ使われる。正規表現ではない |
| `WsDataName` | String | 必須 | コピーするシートの名前(すべてのブックで共通) |
| `WbMergePath` | String | 任意 | まとめ先のブックのパス。相対パスは、このブックのフォルダが基準。指定がなければ、このブック。ファイルがなければ、新規に作成する |

`TargetFolderPath` と `TargetFilePathsCollection` は、どちらか一方だけを指定します。両方指定、または両方なしは、エラーになります。

| メソッド | 説明 |
|---|---|
| `MergeSheets` | シートをコピーして、まとめ先のブックに追加し、保存する |
| `PrintSettings` | 現在の設定を、イミディエイトウィンドウに出力する |

`FilePattern` に、拡張子が3文字のパターン(`*.xls` など)を指定すると、`.xlsx` のファイルも対象になることがあります(Windows のファイル検索の仕様です)。

## 失敗したファイルをやり直す

すでに開いているブック、開けないブック、シートをコピーできないブックは、失敗として記録されます。残りのブックの処理は続き、最後に、失敗したファイルの一覧がイミディエイトウィンドウ(`Ctrl + G`)に出力されます。

```
'コピーに失敗したファイル
paths.Add "C:\work\data\売上_東京.xlsx"
```

出力された `paths.Add` の行を、上の「ファイルを直接指定する場合」の `RunSheetMergerFromPaths` に貼り付ければ、失敗したファイルだけをやり直せます。

指定した名前のシートがないブックは、失敗には含まれません。「対象シートなし」とだけ、ログに出力されます。

## ログとエラー

処理の経過は、イミディエイトウィンドウに出力されます(開始・終了の時間、コピーしたファイルとシート名、スキップしたファイル、失敗したファイル)。

設定が正しくないときなどは、次のエラーが発生します。エラーの番号は、`vbObjectError` に加えた値です。画面に出ている番号から、`vbObjectError` を引くと、元の番号になります。

| 番号 | 内容 |
|---|---|
| 1090 | 指定したフォルダが存在しない |
| 1091 | 対象のデータファイルがない |
| 1092 | まとめ先のブックを使用できない(読み取り専用、同名の別のブックが開いている、保存できない、など) |
| 1099 | 設定の指定が正しくない(必須の設定がない、両方指定、拡張子が対応していない、など) |

## 注意点

- **すでに開いているデータブックは、対象外**です。閉じてしまわないように、触らずに、失敗として記録します。
- **データブックは、読み取り専用で開きます。** 元のブックは変更されません。
- **まとめ先を指定しない場合は、このブック自身が保存されます。** コピーしたシートごと上書きされます。
- **シートの数式**は、他のシートを参照していると、元のブックへの外部リンクになることがあります。
- **Excel の一時ファイル**(`~$` で始まるファイル)は、検索の対象から除外されます。
- 処理中は、画面の更新や警告の表示が止まりますが、エラーで終了したときも、元に戻ります。

## ファイル構成

```
vba/
├─ README.md          このファイル
├─ SheetMerger.cls     本体(クラスモジュール)
├─ SheetMergerRun.bas  実行例(標準モジュール)
└─ docs/images/       説明用の画像
```

## ライセンス

[MIT License](../../LICENSE) です。
