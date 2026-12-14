# WebView2Shape (Excel のシートに、HTML の図形を VBA だけで差し込む)

自作の HTML を、Excel のシートの上に **「HTML の図形」** (WebView2 で描くアドインの図形) として、**VBA の標準メソッドだけで** 差し込む PoC です。\
中身を描くのは、PowerPoint の対話型スライドと同じ部品 (Copilot の **Content Block** アドイン) です。それを Excel に転用しています。\
コード エディターも CDP も Office.js も使いません。

> \[!WARNING]
> **Content Block は、ドキュメントに載っていない Copilot の部品です。この PoC は、保存されたファイルの中身を真似て作っています (2026/12/14 時点)。**\
> Windows 版の Excel for Microsoft 365 でだけ確かめました。Office 側の更新で、動かなくなる場合があります。
> **Excel for the web では描画されません** (「機能エラー この機能のカタログ サーバーに接続できませんでした」と出ます)。

> \[!IMPORTANT]
> **見せるだけの図形です。HTML からセルは読めず、書けません。**\
> [InteractiveCanvas](../InteractiveCanvas/ReadMe.md) (キャンバス) と違い、データ連携 (`getDataBindingValue`) もありません。Office.js も使えません (描画するページが、別のサイトの中に隔離されているため)。

***

## ファイル構成

```
WebView2Shape/
├── ReadMe.md
├── ExcelWebView2Shape.cls        ← 差し込む Class
├── Demo_ExcelWebView2Shape.bas   ← Demo
└── WebView2ShapeTemplate.xml     ← 雛形 (HTML の図形が 1 つ載ったシート 1 枚のブックを、テキストの XML にしたもの)
```

ほかに、リポジトリの `src/classes` の **CharacterCodeConversion.cls** が要ります。\
雛形は、Demo を入れたブックと同じフォルダーに置いてください (無ければ、ファイルを選ぶ画面が出ます)。

***

## 仕組み

### 図形の正体は「コンテンツ アドイン」

[挿入] → [アドイン] で入れる Bing マップなどと同じ、**コンテンツ アドイン** の図形です (VBA から見ると `Shape.Type = 27`、`msoContentApp`)。\
ブックを保存して中を見ると、こうなっています。

```
xl/worksheets/sheet1.xml
 └ drawings/drawing1.xml           ← twoCellAnchor (セルに合わせて置く図形)
    └ mc:AlternateContent
       ├ Choice (we)   → webextensions/webextension1.xml
       │                   <we:reference id="fa000000210" … storeType="sdxcatalog"/>    ← Content Block
       │                   <we:property name="contentBlockHtml" value="&quot;&lt;!DOCTYPE html&gt;…&quot;"/>
       └ Fallback      → 画像 (Content Block を使えない Excel で出る)
```

- アドインは、PowerPoint の対話型スライドと同じ **Content Block (`fa000000210`)** です。
- HTML は、設定値 `contentBlockHtml` に **JSON の文字列** として入っています (さらに XML の属性値としてエスケープ)。
- Content Block は、Excel でもそのまま立ち上がります (`_host_Info=Excel$Win32…`)。HTML は、その中の `web-previewer` のページで描かれます。

### 差し込み方

Excel は、PowerPoint の Flat OPC (テキストの XML 1 つ) を読めません。そこで、キャンバスと同じ方法を使います。

1. 雛形 (Flat OPC と同じ形) の目印を、HTML などに置き換える
2. 部品に分けて、**無圧縮の zip (xlsx)** に組む (CRC32 を計算して並べるだけ。API は使いません)
3. `Sheets.Add Type:="一時ファイル.xlsx"` で、**図形の載ったシートごと** 差し込む

`InsertHtml` (今のシートに置く) は、3 で入れたシートを **「梱包用のシート」** として使います。

```
Sheets.Add Type:=…   → 梱包用のシート「WV2梱包_xxxx」が入る (図形が載っている)
Shape.Copy           → 図形をコピー
TargetSheet.Paste    → 目的のセルの位置に貼り付け (HTML も一緒に移る)
梱包用のシートを消す
```

***

## 使い方

```vba
Dim Builder As ExcelWebView2Shape: Set Builder = New ExcelWebView2Shape
Builder.TemplatePath = ThisWorkbook.Path & "\WebView2ShapeTemplate.xml"

'今のシートの B2 に、480 × 320 ポイントで置く (クリップボードを使います)
Dim Inserted As Shape
Set Inserted = Builder.InsertHtmlFile(ActiveSheet.Range("B2"), "C:\work\clock.html", 480, 320, "時計")

'図形が 1 つ載った新しいシートとして入れる (クリップボードを使いません)
Builder.InsertHtmlFileAsSheet ActiveWorkbook, "C:\work\clock.html", "時計"
```

| メソッド・プロパティ | 中身 |
|---|---|
| `TemplatePath` | 雛形のフルパス。Let した時点で読み込みます |
| `InsertHtml(TargetCell, HtmlText, [Width], [Height], [ShapeName], [AltText])` | HTML の文字列を、`TargetCell` の位置に図形として置きます。返り値は図形 (`Shape`)。大きさはポイント (既定 480 × 320) |
| `InsertHtmlFile(TargetCell, HtmlPath, …)` | ↑の HTML ファイル (UTF-8) 版 |
| `InsertHtmlAsSheet(Workbook, HtmlText, [SheetName], [AfterSheet], [Width], [Height], [ShapeName], [AltText])` | HTML の図形が 1 つ載った新しいシートとして入れます (図形は B2)。返り値は図形。シートは `.Parent` |
| `InsertHtmlFileAsSheet(Workbook, HtmlPath, …)` | ↑の HTML ファイル版 |
| `SaveAsXlsx(HtmlText, SavePath, [SheetName], [ShapeName], [AltText])` | HTML の図形が 1 つ載ったブックを書き出すだけ (確認用) |
| `FitToShape` | html と body を図形いっぱい (100vw × 100vh) にする CSS を足すか。既定は True |
| `ImagePath` | 読み込み中や、Content Block を使えない Excel で出す画像 (PNG / JPEG)。省略時は薄い灰色 |
| `InitialState` | 開いたときの状態 (`contentBlockInitialState`)。JSON の文字列。既定は `{}` |

### Demo

| Demo | 中身 |
|---|---|
| `Demo_InsertSampleShape` | モジュールの中に書いた小さな HTML (タブの切り替え) を、アクティブセルの位置に置きます |
| `Demo_InsertShapeFromFile` | HTML ファイルを選んで、アクティブセルの位置に置きます。ほかの AI に作ってもらった HTML などをどうぞ |
| `Demo_InsertShapeAsSheet` | HTML ファイルを選んで、図形が 1 つ載った新しいシートとして入れます (クリップボードを使いません) |

***

## 注意

- **`InsertHtml` / `InsertHtmlFile` は、クリップボードを使います。** それまでクリップボードに入っていたものは消えます。避けたいときは `InsertHtmlAsSheet` を使ってください。
- `InsertHtml` は、差し込む間だけ対象のブックとシートをアクティブにします (終わったら、元に戻します)。`InsertHtmlAsSheet` は、入れたシートがアクティブになります。
- **描画は、Microsoft のサーバーのページ (`fa000000210.resources.office.net`) の中で行われます。** HTML はブックの中に入りますが、Content Block を読み込めないとき (オフライン等) は描画されません。
- 図形の中身 (HTML) は、VBA からは読めず、書き換えられません。作り直すときは、図形を消して入れ直してください。図形の移動・大きさ・名前・削除は、普通の図形と同じく VBA からできます。
- コピーして貼り付けると、HTML ごと複製されます。
- 同じシートに同じ名前の図形があっても、Excel はそのまま付けます。`InsertHtmlAsSheet` でシートの名前が重なると、Excel が「名前 (2)」のように付け直します。

### HTML を書くときの注意

- `FitToShape` が True (既定) なら、html と body は図形いっぱいの大きさになります。False にすると、web-previewer が当てる `width: fit-content` のため、**中身の大きさに縮んで真ん中に寄ります**。
- 図形が画面の外にある間は、描画するページの大きさが図形と合っていないことがあります (見える所に来ると合います)。

***

## 雛形について

`WebView2ShapeTemplate.xml` は、Flat OPC と同じ形 (`<pkg:package>`) のテキストの XML です。Class が読み込んで、次の目印を置き換えます。

| 目印 | 置き換えるもの |
|---|---|
| `{{ContentBlockHtml}}` | HTML (JSON の文字列にして、XML の属性値としてエスケープ) |
| `{{ContentBlockInitialState}}` | `InitialState` (同上) |
| `{{WebExtensionId}}` | アドインの id (毎回新しく作る GUID) |
| `{{SheetName}}` | シートの名前 (`InsertHtml` では梱包用の名前) |
| `{{ShapeName}}` / `{{AltText}}` | 図形の名前・代替テキスト |

画像 (`/xl/media/image1.png`) は `<pkg:binaryData>` に Base64 で入っています。`ImagePath` を指定すると、その画像に差し替えます (JPEG なら、部品の名前も `.jpeg` にします)。

***

## 確かめたこと

xlflow で起動した Excel で Class を動かしてブックを作り、9222 で開いた Excel で読み取り専用で開いて、CDP で `web-previewer` の中を見ました (2026/12/14、Windows 版 Excel for Microsoft 365)。

- `InsertHtml` を 2 回、`InsertHtmlAsSheet` を 1 回 → 図形 3 つ (どれも `Type = 27`)。位置・大きさ・名前・代替テキストは指定どおり。梱包用のシートは消えて、シートは 2 枚
- 3 つとも Content Block が立ち上がり、それぞれ自分の HTML を描いた (梱包用のシートを消した後でも描く)
- 図形の大きさが、描画するページの大きさになる (500 × 300 ポイント → 667 × 400 px)
- HTML の中の改行・タブ・`"`・`&`・`<>`・`'`・`\` は、そのまま入った
- `FitToShape = False` だと、中身の大きさ (約 203 × 133 px) に縮んで真ん中に寄った。True だと図形いっぱい
- `ImagePath` (PNG) と `InitialState` は、ブックの中に指定どおり入った
- `Demo_InsertSampleShape` は、アクティブセル (F3) に置かれ、タブが描かれた
- シートの名前に `/` を入れるとエラーで止まる。同じシート名を 2 回入れると「同名 (2)」になる
- 試験で作ったブックは、どれも保存せずに閉じた
- Excel for the web で、図形を入れたブックを開くと、図形の場所に「機能エラー この機能のカタログ サーバーに接続できませんでした」と [再試行] が出て、描画されなかった (同じブックは、デスクトップ版では描画された)

## まだ確かめていないこと

- `ImagePath` に JPEG を指定したとき (PowerPoint 版と同じ処理です)
- Mac 版や古い版の Excel で開いたときの見え方
- Excel for the web で描かれない理由 (Web 版の Excel が、アドインのカタログから Content Block を見つけられないのだと思いますが、確かめていません)
- 保護されたブック・シートへの差し込み
