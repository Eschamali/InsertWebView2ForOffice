# InteractiveSlides (PowerPoint の対話型スライドを、VBA だけで差し込む)

PowerPoint には、Copilot が作る「[対話型スライド](https://support.microsoft.com/ja-jp/powerpoint/copilot/create-interactive-slides-with-copilot-in-powerpoint)」があります。スライドの中で HTML が動き、ボタンやタブで表示を切り替えられます。\
ここでは、**自作の HTML を、VBA だけで対話型スライドとして差し込む**方法をまとめます。Copilot も Office.js も CDP も使いません。

> [!WARNING]
> **公開されている仕組みではありません。** Copilot が作るスライドの中身を調べて、同じ形のスライドを作っています。書いてあることは、デスクトップ版 PowerPoint for Microsoft 365 (Windows) で確かめた結果です (2026/12/14 時点、Copilot Content Block 1.0.2612.7001)。Web 版でも、Script Lab で入れた自作の HTML のスライドが描かれるのを確かめました (VBA で入れたファイルを Web 版で開いたときは、まだ試していません)。Mac 版はまだ試していません。仕様が変わると動かなくなるかもしれません。

***

## ファイル構成

```
InteractiveSlides/
├── ReadMe.md
├── PowerPointInteractiveSlide.cls   ← HTML を雛形に埋め込み、スライドとして差し込む Class
├── Demo_PptInteractiveSlide.bas     ← 差し込みの Demo (組み込みの HTML / HTML ファイルを選ぶ)
└── InteractiveSlideTemplate.xml     ← 雛形 (PowerPoint XML プレゼンテーション形式、約 150KB)
```

`PowerPointInteractiveSlide.cls` は、リポジトリの `src/classes` の `CharacterCodeConversion.cls` (UTF-8 の読み書き) を使います。ほかのクラスは要りません。PowerPoint は `Object` (遅延バインディング) で受けるので、参照設定も要りません。

***

## 仕組み

```
HTML ──▶ 雛形 (XML) の目印を置き換える ──▶ %TEMP% に書き出す ──▶ Slides.InsertFromFile ──▶ 対話型スライド
```

- 対話型スライドの正体は、組み込みのアドイン **Copilot Content Block** (`fa000000210`) を置いたスライドです。HTML は、そのアドインの設定値 `contentBlockHtml` に入っています。スライドを表示すると、アドインがこの値を読み、中の iframe (web-previewer) で描画します。
- スライドごと差し込めば、設定値も一緒に入ります。PowerPoint は「PowerPoint XML プレゼンテーション」形式 (Flat OPC。zip ではなく、部品をすべて1つの XML に並べたテキスト) を読めて、`Slides.InsertFromFile` もこの形式を受け付けます。なので VBA は、**テキストを置き換えてファイルに書き、`InsertFromFile` を呼ぶだけ**です。
- 設定値は JSON の値として保存されています。HTML は「JSON の文字列 (`"..."`) にする → XML の属性値にする」の 2 段階でエスケープして埋め込みます。

### ほかの入れ方との比べ

どれで入れても、できあがるスライドは同じ形です (書き出した XML を比べて、違いが中身と管理用の ID だけであることを確かめました)。

| 入れ方 | 使うもの | 自作の HTML |
| --- | --- | --- |
| Copilot に作らせる | Copilot のライセンス (中では非公開の `PptCopilotActionApi`) | 入れられない |
| アドインから `insertSlidesFromBase64` | Script Lab などのアドイン (公開の `PowerPointApi`) | pptx を用意すれば入れられる |
| **VBA から `Slides.InsertFromFile` (ここ)** | **雛形の XML だけ** | **入れられる** |

- Copilot が使っている `PptCopilotActionApi` は、ほかのアドインから呼ぶと `AccessDenied` になります。
- 対話型スライドを描画するのは、組み込みの Copilot Content Block です。Copilot のライセンスが無いと描画されないかどうかは、確かめていません。

***

## 使い方

```vba
Dim PptApp As Object: Set PptApp = GetObject(, "PowerPoint.Application")

Dim Builder As PowerPointInteractiveSlide: Set Builder = New PowerPointInteractiveSlide
Builder.TemplatePath = ThisWorkbook.Path & "\InteractiveSlideTemplate.xml"

'HTML ファイル (UTF-8) を、プレゼンテーションの最後に差し込む
Dim Slide As Object
Set Slide = Builder.InsertHtmlFile(PptApp.ActivePresentation, "C:\work\chart.html", "売上の推移")

'表示すると、HTML が描画されます
PptApp.ActiveWindow.View.GotoSlide Slide.SlideIndex
```

| メンバー | 中身 |
| --- | --- |
| `TemplatePath` | 雛形のフルパス。Let した時点で読み込み、目印がそろっているかを確かめます |
| `FitToSlide` | `html` と `body` をスライドいっぱいの大きさにする CSS を足すか (既定 `True`)。下の「[HTML を書くときの注意](#html-を書くときの注意)」を参照 |
| `ImagePath` | サムネイル兼、印刷などで HTML の代わりに出す画像 (PNG / JPEG) のフルパス。空なら雛形の画像です。下の「[サムネイルと代わりの画像](#サムネイルと代わりの画像)」を参照 |
| `InsertHtml(Presentation, HtmlText, [SlideTitle], [AltText], [InitialState], [InsertAfter])` | HTML の文字列を差し込み、入ったスライドを返します |
| `InsertHtmlFile(Presentation, HtmlFullPath, ...)` | HTML ファイル (UTF-8、BOM 付きでも可) を差し込みます。引数はほかは同じです |
| `BuildXml(HtmlText, ...)` | 差し込む XML の文字列を作るだけです (確認用) |

- `SlideTitle`: スライドのタイトルです。Copilot のスライドと同じく、スライドの上の外側に置くので見えません。スライドの一覧や読み上げに使われます。
- `AltText`: 代替テキストです。省略すると `SlideTitle` と同じにします。
- `InitialState`: 開いたときの状態 (`contentBlockInitialState`) です。JSON の文字列で渡します (例: `"{""tab"":0}"`)。Copilot の HTML はこの値を読みますが、自作の HTML で使うかどうかは自由です。
- `InsertAfter`: このスライド番号の後ろに差し込みます。`0` で先頭、省略すると最後です。

Demo は、Excel で動かす前提です (`ThisWorkbook.Path` と `Application.GetOpenFilename` を使います)。

- `Demo_InsertSampleHtml`: モジュールの中に書いた小さな HTML (タブで切り替えるカード) を差し込みます。
- `Demo_InsertHtmlFile`: HTML ファイルを選んで差し込みます。ほかの AI に作ってもらった HTML などを試せます。続けて、サムネイルにする画像を選べます (キャンセルすると雛形の画像のままです)。

***

## サムネイルと代わりの画像

対話型スライドの図形は、XML では「アドインを動かす版」と「ただの画像の版」の二段構えになっています。

```xml
<mc:AlternateContent>
  <mc:Choice Requires="we pca">   ← 対応している PowerPoint: Copilot Content Block (HTML) を動かす
    <p:graphicFrame> … <we:webextensionref r:id="rId3"/> …
  </mc:Choice>
  <mc:Fallback>                   ← 対応していない環境: 画像 (image1.png) を出す
    <p:pic> … <a:blip r:embed="rId4"/> …
  </mc:Fallback>
</mc:AlternateContent>
```

webextension の側の `<we:snapshot>` (アドインの「最後に見えていた姿」) も、同じ画像を指しています。

| 場面 | 出るもの |
| --- | --- |
| 編集画面・スライドショーで、そのスライドを表示している | HTML (アドインが動く) |
| 左のサムネイル一覧、`Slide.Export` | snapshot の画像 |
| 印刷・PDF・スマートフォン・対応していない PowerPoint | Fallback の画像 |

- Copilot のスライドは、HTML を描画した画面のスクリーンショットを、この画像に入れています。
- `ImagePath` を指定すると、雛形の画像の代わりに、その画像を入れます。Snipping Tool で撮った画像などをそのまま使えます。
- PNG と JPEG に対応しています。どちらかは、拡張子ではなくファイルの先頭のバイトで見分けます。JPEG のときは、雛形の部品名 (`image1.png` → `image1.jpeg`) と Content-Type も合わせて変えます。
- 画像はスライドいっぱい (16:9) に引き伸ばされます。1280 × 720 などの 16:9 の画像を使ってください。
- 表示して HTML が描画された後も、サムネイルは差し込んだときの画像のままでした。PowerPoint が自分で撮り直すかは、確かめていません。

***

## HTML を書くときの注意

- **1 ファイルで完結させてください。** CSS と JavaScript は HTML の中に書きます。画像も data URL などで埋め込みます。外部への通信や、外部のファイルの読み込みが許されるかは確かめていません。
- **スクリプトは IIFE (`(function(){ ... })();`) で包んでください。** web-previewer は、HTML を差し替えるときにページを読み直さず、同じ JS の環境に入れ直します。トップレベルで `let` や `const` を宣言すると、差し替えのときに同じ名前がぶつかって、スクリプトが丸ごと動かなくなります。
- **大きさの決まらない HTML は、幅が 0 になって何も見えません。** web-previewer は、`<html>` に `width: min-content` (描画の後は `fit-content`) を、`<body>` に `width: fit-content` を当てます。中身に合わせて縮むので、次のような HTML は幅が 0 になります。
  - 中身が `position: absolute` の要素だけ
  - `canvas` の大きさを、親の要素の幅 (`clientWidth`) に合わせている
  
  `FitToSlide` が `True` (既定) のときは、`</head>` の前に `html,body{width:100vw!important;height:100vh!important}` を足して、これを打ち消します。スライドより大きな中身を、previewer に縮めて見せたい HTML では `False` にしてください。HTML の側で直すなら、Copilot の HTML と同じく `html, body { width: 100%; height: 100% }` のように大きさをはっきり書くか、外側の要素を `100vw` × `100vh` にします。
- 描画される大きさは、スライドいっぱい (16:9、デスクトップ版の編集画面では 1280 × 720 でした) です。
- previewer は、HTML の `<style>` と `<script>` を、作り直して入れます (`id` が `dynamic-style-0` や `dynamic-script-0` に変わります)。`<style>` や `<script>` に付けた属性を当てにしないでください。
- 印刷、PDF、スマートフォンなどでは、HTML の代わりに画像が表示されます (上の「[サムネイルと代わりの画像](#サムネイルと代わりの画像)」を参照)。

***

## 雛形について

`InteractiveSlideTemplate.xml` は、Copilot が作った対話型スライドを1枚だけ「PowerPoint XML プレゼンテーション」形式で保存し、次の手を加えたものです。

- 要らない部品を外した: サムネイル、文書のプロパティ (作成者名など)、メタデータ、ノート
- HTML の代わりに表示される画像 (Fallback / snapshot) を、汎用の小さな画像 (約 20KB) に差し替えた
- 中身を次の目印に置き換えた

| 目印 | 場所 | 置き換えるもの |
| --- | --- | --- |
| `{{ContentBlockHtml}}` | `ppt/webextensions/webextension1.xml` | HTML (JSON の文字列 → XML の属性値) |
| `{{ContentBlockInitialState}}` | 同上 | 開いたときの状態 (同上) |
| `{{WebExtensionId}}` | 同上 | アドインの ID。差し込むたびに新しく作ります |
| `{{SlideTitle}}` | `ppt/slides/slide1.xml` | タイトル (XML のテキスト) |
| `{{AltText}}` | 同上 (2 か所) | 代替テキスト (XML の属性値) |

雛形を作り直すときは、対話型スライドを1枚だけ含むプレゼンテーションを、「名前を付けて保存」の「PowerPoint XML プレゼンテーション (*.xml)」(VBA なら `SaveCopyAs パス, 34`) で保存し、上の目印を入れます。

***

## 確かめたこと

- `Demo_InsertSampleHtml` で差し込んだスライドが、表示すると描画され、ボタンでカードが切り替わること
- `\` `"` `&` `<` `>`、タブ、CR/LF、制御文字、日本語、絵文字を含む HTML ファイル (BOM 付き) を `InsertHtmlFile` で差し込み、アドインの設定値として読んだ HTML が元のファイルと1文字も違わないこと (BOM は外れる。`FitToSlide` を足す前の版で確認)。HTML の中のスクリプトも動くこと
- `position: absolute` の要素と、親の幅に合わせる `canvas` だけでできた HTML (時計のアニメーション) が、`FitToSlide` なしでは幅 0 で何も見えず、`FitToSlide` ありでは 1280 の幅で描画され、アニメーションも動くこと
- タイトルと代替テキストに `<&>"` を入れても崩れないこと
- 一時ファイルが、差し込んだ後に消えること
- `ImagePath` に PNG・JPEG を指定して差し込むと、`Slide.Export` で書き出した画像がその画像になること (左のサムネイル一覧は、画面では見ていない)。JPEG に差し替えたスライドでも HTML が描画されること。PNG・JPEG ではないファイルを指定するとエラーになること
- 雛形の HTML を JSON の文字列にせずに入れると、設定値が空になり、何も描画されないこと (2 段階のエスケープが要る理由)
- Copilot のライセンスが無いアカウントでも表示できたこと

## まだ確かめていないこと

- Mac 版の PowerPoint、VBA で入れたスライドを Web 版で開いたとき、古い PowerPoint (Copilot Content Block が無いもの) での表示
- 4:3 など、16:9 以外のスライドの大きさのプレゼンテーションに差し込んだときの見え方
- HTML から外部への通信 (fetch、CDN の読み込みなど) が許されるか
- 差し込んだスライドを保存して開き直したときに、そのまま描画されるか
