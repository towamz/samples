# BookMerger(VBA版)

フォルダにある複数のExcelブックから、指定した名前のシートを集めて、1つのブックにまとめる VBA のクラスです。

仕様の全体は、[共通のREADME](../README.md)を参照してください。このページでは、VBA版の使い方を説明します。

<!-- TODO: デモ動画(YouTube)のサムネイルとリンクを入れる
## デモ動画

[![BookMerger VBA版のデモ](https://img.youtube.com/vi/動画ID/hqdefault.jpg)](https://www.youtube.com/watch?v=動画ID)
-->

<!-- TODO: 実行前(フォルダの中身)と実行後(ブック名のシートが並んだ状態)の画像を入れる
![実行前](docs/images/before.png)
![実行後](docs/images/after.png)
-->

## 動作環境

- Windows 版の Excel(デスクトップ版)
  - ファイルの検索などに `Scripting.FileSystemObject` を使っているため、Mac では動きません。
- マクロを有効にして使います。
- 動作を確認した環境: <!-- TODO: Excel のバージョンを書く -->

## 入手方法

### 試すだけの場合

[Releases](https://github.com/towamz/samples/releases) から zip をダウンロードします。デモ用のブック(`BookMerger_Demo.xlsm`)と、ダミーのデータ(`sample-data/`)が入っています。

1. zip を展開します。フォルダの並びは、そのまま保ってください。
2. 展開した `BookMerger_Demo.xlsm` を右クリックして、「プロパティ」を開き、「許可する」にチェックを入れます(ダウンロードしたファイルは、ブロックされているため)。
3. ブックを開いて、マクロを有効にします。
4. `Module_Demo` の `Demo` を実行します。

### 自分のブックに取り込む場合

1. VBE(`Alt + F11`)を開きます。
2. 「ファイル」→「ファイルのインポート」で、`BookMerger.cls` を取り込みます。使い方のサンプル(`Module_Demo.bas`)も、同じように取り込めます。

ソースファイルの文字コードは、Shift-JIS(VBE の標準)です。テキストエディタで開くときは、文字コードを指定してください。

## 使い方

```vba
Sub Demo()
    Dim BM As New BookMerger

    BM.TargetFolderPath = "..\sample-data"    'このブックのフォルダからの相対パス
    BM.FilePattern = "*.xlsx"
    BM.WsDataName = "データ"
    BM.WbMergePath = "取りまとめ.xlsx"         'このブックと同じフォルダに作成する
    BM.MergeSheets
End Sub
```

`sample-data` の各ブックにある `データ` シートが、`取りまとめ.xlsx` にコピーされます。シート名は、元のブック名です。

`WbMergePath` を省略すると、このマクロを実行しているブックの末尾に、シートが追加されます。この場合は、**このブック自身が上書き保存されます**。

### ファイルを直接指定する場合

フォルダを検索する代わりに、フルパスを入れた `Collection` を渡せます。

```vba
Sub Demo_Paths()
    Dim BM As New BookMerger
    Dim paths As New Collection

    paths.Add "C:\work\data\売上_東京.xlsx"
    paths.Add "C:\work\data\売上_大阪.xlsx"

    Set BM.TargetFilePathsCollection = paths    'Collectionは Set で代入する
    BM.WsDataName = "データ"
    BM.MergeSheets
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

出力された `paths.Add` の行を、上の「ファイルを直接指定する場合」の `Demo_Paths` に貼り付ければ、失敗したファイルだけをやり直せます。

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
├─ BookMerger.cls     本体(クラスモジュール)
├─ Module_Demo.bas    使い方のサンプル
└─ docs/images/       説明用の画像
```

## ライセンス

[MIT License](../../LICENSE) です。
