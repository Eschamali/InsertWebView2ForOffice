# InteractiveView (Word の対話型ビューを、VBA だけで差し込む)

Word には、Copilot が作る「対話型ビュー」(Interactive View。新しい名前は「対話型キャンバス」) があります。文書の内容を、HTML で動くダッシュボードのように見せる機能です。\
ここでは、**自作の HTML を、VBA だけで対話型ビューとして差し込む**方法をまとめます。Copilot も Office.js も CDP も使いません。

> [!WARNING]
> **公開されている仕組みではなく、まだ一般に開放されてもいない機能です。** 書いてあることは、デスクトップ版 Word for Microsoft 365 (Windows、Insider、16.0.20813.20006) で確かめた結果です (2026/12/18 時点)。仕様が変わると動かなくなるかもしれません。\
> **描画には、Word 本体の機能フラグが要ります** (下の「[描画に必要なもの](#描画に必要なもの)」)。フラグの無い Word では描画されず、本文の左上に「このビジュアルは、お使いのバージョンの Excel では利用できません」が 1 文字ずつ縦に並びます (下の「[フラグの無い Word で開くと](#フラグの無い-word-で開くと)」)。

***

## ファイル構成

```
InteractiveView/
├── ReadMe.md
├── WordInteractiveView.cls          ← HTML を雛形に埋め込み、文書に差し込む Class
├── Demo_WordInteractiveView.bas     ← 差し込みの Demo (文書の概要 / HTML ファイルを選ぶ / 消す)
└── InteractiveViewTemplate.xml      ← 雛形 (Word XML ドキュメント形式、約 5KB)
```

`WordInteractiveView.cls` は、リポジトリの `src/classes` の `CharacterCodeConversion.cls` (UTF-8 の読み書き) を使います。ほかのクラスは要りません。Word は `Object` (遅延バインディング) で受けるので、参照設定も要りません。\
雛形は、[Build/WordCanvas/make_template.mjs](../../../Build/WordCanvas/make_template.mjs) で作りました (手本は、CDP で作って保存した `Build/WordCanvas/WebView2Word.docx`)。

***

## 仕組み

```
HTML ──▶ 雛形 (XML) の目印を置き換える ──▶ %TEMP% に書き出す ──▶ Range.InsertFile ──▶ 対話型ビュー
```

対話型ビューの入った docx を開くと、ビューは「文書の付属物」ではなく、**本文の中の 1 つの図形**でした。

| 部分 | 中身 |
| --- | --- |
| 置き場所 | 先頭の段落にくっついた、浮いた図形 (`wp:anchor`)。文字の後ろ、折り返しなし |
| 大きさ | 1pt 四方 (12700 EMU)。本文の上では、ほぼ見えない |
| 目印 | 図形の代替テキスト `Microsoft.Word.InteractiveView/v1\|index.html` |
| HTML | `word/charts/chartEx1.xml` の `<cx:dashboard entrypoint="index">` → `<cx:artifact name="index" type="html">` のテキスト |
| 対応していない Word 向け | `mc:Fallback` に 3×4 ピクセルの画像 (移動・選択などを禁止) |

- HTML の入れ物は、**Excel のキャンバスと同じ chartEx の `<cx:dashboard>`** です ([Excel/InteractiveCanvas](../../Excel/InteractiveCanvas) を参照)。chartEx は、Word・Excel・PowerPoint が共通で持つ新しい形式のグラフの入れ物です。
- 描画するのも、Excel のキャンバスと同じアドイン (`fa000000196.resources.office.net/…/excel.html`) でした。Word でもページの名前は `excel.html` のままです。
- 本文の図形なので、Word の昔からある `Range.InsertFile` で、ほかの文書から運べます。Word は「Word XML ドキュメント」形式 (Flat OPC。zip ではなく、部品をすべて 1 つの XML に並べたテキスト) を読めるので、VBA は **テキストを置き換えてファイルに書き、`InsertFile` を呼ぶだけ**です。

***

## 使い方

```vba
Dim WordApp As Object: Set WordApp = GetObject(, "Word.Application")

Dim View As WordInteractiveView: Set View = New WordInteractiveView
View.TemplatePath = ThisWorkbook.Path & "\InteractiveViewTemplate.xml"

'HTML ファイル (UTF-8) を、開いている文書に差し込む (今あるビューは置き換わります)
View.InsertHtmlFile WordApp.ActiveDocument, "C:\work\dashboard.html"
```

差し込んだら、Word のリボンの **「対話型キャンバス」** タブを開くと、HTML が描画されます。

| メンバー | 中身 |
| --- | --- |
| `TemplatePath` | 雛形のフルパス。Let した時点で読み込み、目印がそろっているかを確かめます |
| `HasInteractiveView(Document)` | 文書に対話型ビューがあるかを返します |
| `RemoveInteractiveView(Document)` | 文書の対話型ビューを消し、消した数を返します |
| `InsertHtml(Document, HtmlText)` | HTML の文字列を差し込みます。今あるビューは、先に消します |
| `InsertHtmlFile(Document, HtmlFullPath)` | HTML ファイル (UTF-8、BOM 付きでも可) を差し込みます |
| `BuildXml(HtmlText)` | 差し込む XML の文字列を作るだけです (確認用)。UTF-8 で保存すれば、Word でそのまま開けます |

Demo は、Excel で動かす前提です (`ThisWorkbook.Path` と `Application.GetOpenFilename` を使います)。

| マクロ | すること |
| --- | --- |
| `Demo_InsertDocumentSummary` | 開いている文書の見出し (見出し 1〜3) と文字数を、VBA で HTML に組み込んで差し込みます |
| `Demo_InsertHtmlFile` | HTML ファイルを選んで差し込みます |
| `Demo_RemoveInteractiveView` | 開いている文書の対話型ビューを消します |

***

## 描画に必要なもの

2026/12/18 時点では、Word 本体の機能フラグが入っていないと、対話型ビューは使えません (Copilot も「未対応」と答えます)。次の 2 つを、レジストリに入れると使えるようになりました。管理者権限は要りません。**未公開の機能を手で開けることになるので、試すのは自己責任で、捨ててよい文書で行ってください。**

```powershell
$k = 'HKCU:\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\word'
New-ItemProperty -Path $k -Name 'Microsoft.Office.Word.InteractiveViewV1' -Value 'true' -PropertyType String -Force
New-ItemProperty -Path $k -Name 'Microsoft.Office.Word.InteractiveViewReadApis' -Value 'true' -PropertyType String -Force
```

Word を開き直すと効きます。元に戻すときは、2 つの値を消してください。

```powershell
Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\word' -Name 'Microsoft.Office.Word.InteractiveViewV1','Microsoft.Office.Word.InteractiveViewReadApis'
```

- フラグの名前は、`WWLIB.DLL` の中の名前 (`InteractiveViewV1`、`InteractiveViewReadApis`) に、Excel のフラグと同じ決まりで `Microsoft.Office.Word.` を付けたものです。
- フラグを入れると、Copilot の内部 API の `getVersion` が `interactiveView: 0` から `1` に変わりました。

***

## 確かめたこと (2026/12/18)

差し込みは、Excel から、別に起動した Word (見えない状態) を操作して確かめました。描画は、フラグを入れた Word の画面で、VBA で入れた文書を開いて確かめました。

| 試したこと | 結果 |
| --- | --- |
| 本文が 2 段落の新しい文書に差し込む | 図形 1 つ (`Type = 3`、名前 `index.html`、代替テキストが目印、1pt 四方)。本文の文字と段落の数は変わらない |
| 保存して開き直す | 図形はそのまま残る |
| もう一度差し込む (置き換え) | 図形は 1 つのまま。保存した docx の chartEx の HTML が、新しいものに変わった |
| 雛形の XML を `Documents.Open` で直接開く | 図形 1 つを持つ、本文が空の文書として開ける |
| `RemoveInteractiveView` | 図形が消え、本文はそのまま |
| 先頭の段落が「見出し 1」の文書に差し込む | 見出しの書式も残る (下の「段落のつなぎ直し」) |
| 保存した docx の中身 | `word/charts/chartEx1.xml` が 1 つ、`descr` の目印も手本と同じ |
| **VBA で入れた文書を、フラグを入れた Word の画面で開く** | **「対話型キャンバス」タブで HTML が描画された** (時計の HTML で、約 57fps で動いた)。タブには「リンクのコピー」「削除」「閉じる」のボタンがある |

### フラグの無い Word で開くと

レジストリのフラグを消して、同じ文書を開いたときの見え方です。

- 「対話型キャンバス」タブは出ず、HTML は描画されません。
- 本文の左上に、**「このビジュアルは、お使いのバージョンの Excel では利用できません」** が 1 文字ずつ縦に並びます。Word なのに「Excel」と出ます。
- 文書は壊れず、本文の文字もそのままです。

理由は次のとおりだと考えています (推測)。

- 今の Word は chartEx (`cx7`) を知っているので、`mc:Fallback` の画像ではなく、`mc:Choice` の chartEx を読みます。
- ところが chartEx の描画の部品は `<cx:dashboard>` を描けないので、Excel のキャンバスと同じ「このビジュアルは〜利用できません」の代わりの文字を出します。
- その文字を、幅 1pt の図形の中に折り返して書くので、1 文字ずつ縦に並びます。
- `mc:Fallback` の 3×4 ピクセルの画像が出るのは、chartEx を知らない古い Word だけのはずです (試していません)。

対応していない Word でどう見せるかは、まだ決まっていないのかもしれません。

### 段落のつなぎ直し

`Range.InsertFile` は、雛形の段落を段落記号ごと入れるので、そのままだと先頭に空の段落が 1 つ増えます。`InsertHtml` は、その段落記号を消して、図形を元の先頭の段落にくっつけ直します。

- `Paragraphs(1).Range.Characters.Last.Delete` で消すと、**図形まで消えました**。段落記号の 1 文字だけを `Range(終わり - 1, 終わり)` で指して消しています。
- 段落をつなぐと、残った段落の書式が雛形の「標準」になりました。差し込む前の先頭の段落のスタイルと段落書式を覚えておき、戻しています。

***

## 注意

- **文書に持てる対話型ビューは 1 つです。** `InsertHtml` は、今あるビューを消してから差し込みます。
- **名前は `index` に決め打ちです。** Word のキャンバスは、`Entrypoint` の設定 (`index`) と同じ名前の HTML を読みに行きます。CDP で名前を変えて入れ直したときは、設定が古いまま残って、真っ白になりました。
- **HTML は差し込んだ時点で固定です。** 文書を直しても、ビューは変わりません。VBA で HTML を作るときに、文書の内容を埋め込んでください (`Demo_InsertDocumentSummary` がその例です)。
- **図形は先頭の段落にくっついています。** その段落を消すと、ビューも消えるはずです (試していません)。
- 外への通信、Worker などの制限は、Excel のキャンバスと同じはずです (同じ部品のため。Word では試していません)。

***

## まだ確かめていないこと

- chartEx を知らない古い Word で開いたときの見え方 (`mc:Fallback` の画像になるはず)
- フラグの無い Word で「縦に並ぶ文字」を出さない方法 (図形の大きさを変えるなど)
- Web 版・Mac 版での動き
- `<cx:bindings>` (Excel のキャンバスのデータ連携の枠) が、Word で何かにつながるか
- 表の中・ヘッダー・テキスト ボックスなど、本文の先頭以外への差し込み
