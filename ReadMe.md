# InsertWebView2ForOffice

**～ 文書の中の HTML を、VBA だけで差し込む ～**

![Banner](Benner.gif)

> \[!CAUTION]
> **公開されている仕組みではありません。**\
> Office が保存したファイルの中身を調べて、同じ形のファイルを VBA で組み立てて差し込んでいます (2026/12/14 時点)。\
> Windows 版の Microsoft 365 (Excel / PowerPoint) でだけ確かめました。Office 側の更新で、動かなくなる場合があります。

***

## これはなに？

Excel のキャンバスや、PowerPoint の対話型スライドのように、Office の文書の中で **WebView2 が HTML を描く部品** が増えてきました。\
ふつうは Copilot に作らせるか、Office.js (コード エディターやアドイン) から入れるものです。

ところが、部品の正体は **ファイルの中の XML** でした。\
そこで、その部品が 1 つだけ入ったファイルを VBA で組み立てて、**Office の標準メソッドで、ファイルごと差し込みます。**

```
HTML ─▶ 雛形 (XML) の目印を置き換える ─▶ 一時ファイルに書き出す ─▶ Sheets.Add Type:=… / Slides.InsertFromFile ─▶ 文書の中の HTML
```

使うのは、VBA と Office の標準メソッドだけです。

- Copilot は使いません (ライセンスも要りません)
- Office.js も、アドインも、コード エディターも使いません
- CDP も、外部の DLL も、API の宣言も使いません

> \[!IMPORTANT]
> **できるのは「挿入」だけです。**\
> 差し込んだ後の HTML を VBA から読んだり書き換えたりはできません。作り直すときは、消して入れ直してください。\
> 差し込んだ後の中身を操作したいときは、Office.js (CDP 経由なら [StarterWebScrapingKit](https://github.com/Eschamali/StarterWebScrapingKit) の Extensions ブランチの OfficeAddinViaVBA) を使います。

***

## 差し込めるもの

| | [InteractiveCanvas](CaseSrc/Excel/InteractiveCanvas/ReadMe.md) | [WebView2Shape](CaseSrc/Excel/WebView2Shape/ReadMe.md) | [InteractiveSlides](CaseSrc/PowerPoint/InteractiveSlides/ReadMe.md) |
| --- | --- | --- | --- |
| アプリ | Excel | Excel | PowerPoint |
| 何が入るか | キャンバス (`workbook.dashboards`) | シートの上の「HTML の図形」 | 対話型スライド |
| 器 | グラフシート (chartEx) | コンテンツ アドインの図形 (Content Block) | コンテンツ アドインのスライド (Content Block) |
| HTML のしまい場所 | `<cx:artifact>` のテキスト | 設定値 `contentBlockHtml` (JSON の文字列) | 設定値 `contentBlockHtml` (JSON の文字列) |
| 差し込む VBA | `Sheets.Add Type:=一時ファイル.xlsx` | `Sheets.Add Type:=一時ファイル.xlsx` (+ 図形のコピーと貼り付け) | `Slides.InsertFromFile` |
| 差し込むファイル | 無圧縮の zip (VBA で組む) | 無圧縮の zip (VBA で組む) | PowerPoint XML プレゼンテーション (テキストの XML) |
| セルとのデータ連携 | **あり** (`getDataBindingValue`) | なし | なし |
| 差し込んだ後に VBA から見えるか | 見えない (`Sheets` に出ない) | 見える (`Shape.Type = 27`。移動・大きさ・削除はできる) | 見える (`Slide`) |
| Web 版で描かれるか | 描かれる | 描かれない | 描かれる |

Excel は、テキストの XML 1 つで書いたファイル (Flat OPC) を `Sheets.Add` で読めません。そこで Excel の 2 つは、雛形をテキストの XML で持っておき、差し込むたびに **無圧縮の zip (xlsx) を VBA で組み立てます** (CRC32 も VBA で計算します)。\
PowerPoint は Flat OPC をそのまま読めるので、目印を置き換えてファイルに書き、`Slides.InsertFromFile` を呼ぶだけです。

WebView2Shape は、PowerPoint の対話型スライドと同じ部品 (Copilot Content Block、`fa000000210`) を Excel に転用したものです。

***

## 使い始め方

1. 使いたいもののフォルダー (`CaseSrc/…`) から、Class (`.cls`) と Demo (`.bas`) を、VBE でブックに取り込みます。
2. リポジトリの `src/classes` から、**CharacterCodeConversion.cls** を取り込みます (UTF-8 の読み書きに使います)。InteractiveCanvas でデータ連携を付けるときは、**Dictionary.cls** も取り込みます。
3. 雛形 (`…Template.xml`) を、取り込んだブックと同じフォルダーに置きます (無ければ、ファイルを選ぶ画面が出ます)。
4. Demo を動かします。

| Demo | 差し込むもの |
| --- | --- |
| `Demo_InsertSampleCanvas` / `Demo_InsertCanvasFromFile` / `Demo_InsertCanvasWithBinding` | キャンバス (アクティブなブックへ) |
| `Demo_WebView2SheetFlash` の `Flashゲーム起動` など | Flash (Ruffle + SWF) を動かすキャンバス (データの枠を用意したブックへ) |
| `Demo_InsertSampleShape` / `Demo_InsertShapeFromFile` / `Demo_InsertShapeAsSheet` | HTML の図形 (アクティブセルの位置、または新しいシート) |
| `Demo_InsertSampleHtml` / `Demo_InsertHtmlFile` | 対話型スライド (開いている PowerPoint へ。Demo は Excel から動かします) |

`…FromFile` の Demo では、ほかの AI に作ってもらった HTML などをそのまま試せます。\
使い方・引数・HTML を書くときの注意は、それぞれの ReadMe にまとめています。

***

## HTML を書くときの共通の注意

- **1 ファイルで完結させてください。** CSS と JavaScript は HTML の中に書き、画像も data URL などで埋め込みます。
- 描画は Microsoft のサーバーのページ (`*.resources.office.net`) の中で行われます。HTML は文書の中に入りますが、そのページを読み込めないとき (オフラインなど) は描画されません。
- Content Block (WebView2Shape と InteractiveSlides) では、**スクリプトを IIFE (`(function(){ … })();`) で包んでください。** HTML を差し替えるときに同じ JS の環境に入れ直すので、トップレベルの `let` / `const` がぶつかると、スクリプトが丸ごと動かなくなります。
- 描かれる大きさの決まり方は、部品ごとに違います (キャンバスは幅いっぱいで高さは中身次第、Content Block は図形・スライドいっぱい)。詳しくは、それぞれの ReadMe を見てください。

***

## フォルダ構成

```
InsertWebView2ForOffice/
├── ReadMe.md
├── Benner.gif
├── src/
│   └── classes/
│       ├── CharacterCodeConversion.cls   ← UTF-8 の読み書き (全部で使う)
│       └── Dictionary.cls                ← InteractiveCanvas のデータ連携で使う
└── CaseSrc/
    ├── Excel/
    │   ├── InteractiveCanvas/            ← キャンバス
    │   └── WebView2Shape/                ← HTML の図形
    └── PowerPoint/
        └── InteractiveSlides/            ← 対話型スライド
```

それぞれのフォルダーには、Class・Demo・雛形 (`…Template.xml`)・ReadMe が入っています。

***

## StarterWebScrapingKit との関係

この仕組みは、[StarterWebScrapingKit](https://github.com/Eschamali/StarterWebScrapingKit) (令和のIE) で、Excel のキャンバスや PowerPoint の対話型スライドを CDP で調べていて見つけたものです。\
CDP とは関係なくなったので、別のリポジトリにしました。

| | StarterWebScrapingKit (OfficeAddinViaVBA) | InsertWebView2ForOffice (ここ) |
| --- | --- | --- |
| 入口 | CDP で Office.js のページにつなぐ | Office の標準メソッドだけ |
| 準備 | Office を CDP のポートを開けて起動する | 雛形の XML を置くだけ |
| 差し込み | できる | できる |
| 差し込んだ後の読み出し・書き換え | できる | できない |

***

## 確かめた環境

- Windows 版の Excel / PowerPoint for Microsoft 365 (バージョン 16.0、ビルド 20808)
- Copilot Content Block 1.0.2612.7001
- 2026/12/14 時点

確かめたこと・まだ確かめていないことの一覧は、それぞれの ReadMe の最後にあります。
