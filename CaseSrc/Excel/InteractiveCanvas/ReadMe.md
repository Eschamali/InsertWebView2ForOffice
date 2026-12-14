# InteractiveCanvas (Excel のキャンバスを、VBA だけで差し込む)

自作の HTML を、Excel の「キャンバス」(`workbook.dashboards`。**WebView2ワークシート** とも呼んでいます)として、**VBA の標準メソッドだけで** 差し込む PoC です。\
Office.js で `workbook.dashboards` を扱う DashboardClass (StarterWebScrapingKit の Extensions ブランチ) と違い、コード エディターも CDP も Office.js も使いません。

> \[!WARNING]
> **キャンバスは、ドキュメントに載っていない beta の機能です。この PoC は、保存されたファイルの中身を真似て作っています (2026/12/14 時点)。**\
> Windows 版の Excel for Microsoft 365 でだけ確かめました。Office 側の更新で、動かなくなる場合があります。

***

## ファイル構成

```
InteractiveCanvas/
├── ReadMe.md
├── ExcelInteractiveCanvas.cls       ← 差し込む Class
├── Demo_ExcelInteractiveCanvas.bas  ← Demo
├── Demo_WebView2SheetFlash.bas      ← Demo (キャンバスで Flash を動かす。Ruffle と SWF をセルに置いて、データ連携で渡す)
└── InteractiveCanvasTemplate.xml    ← 雛形 (キャンバス 1 つだけのブックを、テキストの XML にしたもの)
```

ほかに、リポジトリの `src/classes` の **CharacterCodeConversion.cls** が要ります。データ連携を付けるときは、同じ所の **Dictionary.cls** も使います。\
雛形は、Demo を入れたブックと同じフォルダーに置いてください (無ければ、ファイルを選ぶ画面が出ます)。

***

## 仕組み

### キャンバスの器は「グラフシート」

キャンバスの入ったブックを保存して、中を見ると、こうなっています。

```
xl/workbook.xml           <sheet name="売上パフォーマンス" … />   ← 普通のシートと同じ並び
 └ chartsheets/sheet2.xml         ← グラフシート
    └ drawings/drawing3.xml       ← mc:AlternateContent
       ├ Choice (cx7)  → charts/chartEx1.xml
       │                   <cx:dashboard entrypoint="index">
       │                     <cx:bindings> … </cx:bindings>                     ← データ連携
       │                     <cx:artifacts><cx:artifact name="index" type="html">&lt;!DOCTYPE html&gt;…
       └ Fallback      → charts/chart2.xml   ← 空の棒グラフ +「このビジュアルは、お使いのバージョンの Excel では利用できません」
```

HTML は、新しい形式のグラフ (chartEx。じょうごグラフなどと同じ仕組み) の中に、XML のエスケープだけしてそのまま入っています。

### 差し込み方

PowerPoint の対話型スライド ([PowerPoint/InteractiveSlides](../../PowerPoint/InteractiveSlides/ReadMe.md)) と同じ考え方で、「器を 1 つ持ったファイル」を差し込みます。

| | PowerPoint | Excel (この PoC) |
| --- | --- | --- |
| 器 | コンテンツ アドインのスライド | グラフシート (chartEx) |
| HTML の入れ方 | JSON の文字列 → XML の属性値 | XML のテキスト (エスケープだけ) |
| 差し込む VBA | `Slides.InsertFromFile` | `Sheets.Add Type:=ブックのパス` |
| 差し込むファイル | Flat OPC (テキストの XML) | xlsx (zip) |

Excel は Flat OPC (テキストの XML 1 つ) を読めません (「XML を開く」の画面になります)。そこでこの Class は、雛形を Flat OPC と同じ形で持っておき、差し込むたびに次のことをします。

1. 雛形の目印 (`{{CanvasHtml}}`・`{{CanvasName}}`・データ連携の 2 つ) を置き換える
2. `<pkg:part>` ごとに部品へ分け、`[Content_Types].xml` を作る
3. **無圧縮の zip** に組んで、`%TEMP%` に `.xlsx` で書き出す (CRC32 は VBA で計算します。API も外部の部品も使いません)
4. `Workbook.Sheets.Add Type:=一時ファイル` で差し込み、一時ファイルを消す

差し込み先のブックは、**開いたままで構いません。**

***

## 使い方

```vba
Dim Builder As ExcelInteractiveCanvas
Set Builder = New ExcelInteractiveCanvas
Builder.TemplatePath = ThisWorkbook.Path & "\InteractiveCanvasTemplate.xml"

'HTML の文字列を差し込む
Builder.InsertHtml ActiveWorkbook, Html, "売上の推移"

'HTML ファイル (UTF-8) を差し込む
Builder.InsertHtmlFile ActiveWorkbook, "C:\work\clock.html", "時計"

'データ連携を付ける (キーが "name" と "address" の Dictionary の配列)
Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
Bindings(0).Add "name", "sales": Bindings(0).Add "address", "キャンバス用サンプル!A1:F13"   'name は HTML に合わせる
Builder.InsertHtmlFile ActiveWorkbook, "C:\work\時計と変更履歴.html", "時計と変更履歴", Bindings

'5 つ目の引数のシートの後ろに入ります (省略すると最後)
Builder.InsertHtml ActiveWorkbook, Html, "売上の推移", , ActiveWorkbook.Sheets("Sheet1")
```

| メンバー | 内容 |
| --- | --- |
| `TemplatePath` | 雛形のフルパス。Let した時点で読み込み、目印が欠けていたらエラーにします |
| `InsertHtml(Workbook, HtmlText, [CanvasName], [DataBindings], [AfterSheet])` | HTML の文字列を、キャンバスとして差し込みます。`AfterSheet` を省略すると、最後のシート (VBA から見えるもの) の後ろに入ります |
| `InsertHtmlFile(Workbook, HtmlPath, [CanvasName], [DataBindings], [AfterSheet])` | HTML ファイル (UTF-8、BOM はあってもなくても可) を差し込みます |
| `SaveAsXlsx(HtmlText, CanvasName, SavePath, [DataBindings], [SourceWorkbook])` | 差し込む代わりに、キャンバス 1 つだけのブックを書き出します (確認用。そのまま Excel で開けます) |

### データ連携 (DataBindings)

DashboardClass の `Add` と同じ形で、キーが `"name"` と `"address"` の Dictionary の配列で渡します。

| address の書き方 | 入るもの |
| --- | --- |
| `シート名!A1:F13`、`'シート 名'!A1:F13` | その範囲 (絶対参照 `$A$1:$F$13` にします) |
| `テーブル名` | テーブル全体 (見出しを含む) の、**差し込む時点の** 範囲 |
| `名前` (名前の管理の名前) | その名前が指す、**差し込む時点の** 範囲 |

- 省略すると、何も指さない連携 `unused` (`#REF!`) を 1 つだけ入れます。Excel は、連携が 1 つも無いキャンバスを受け付けないためです。
- 差し込む前に、範囲・テーブル・名前が差し込み先のブックにあるかを確かめます。無ければエラーにします。
- HTML からは `await window.getDataBindingValue('sales')` で 2 次元配列の JSON が読め、セルが変わると `dataBindingKeyChanged` イベントが届きます。
- **テーブル名・名前は、差し込む時点のセル範囲に置き換えます。** テーブルに行を足しても、連携の範囲は伸びません。雛形の中で `テーブル名[]` のように書くと、Excel が差し込むときに連携ごと捨ててしまうためです。
  - Office.js (DashboardClass) にテーブル名を渡したときは `テーブル名[]` になります。見出しを含むかなど、値の形が同じかは確かめていません。
- 範囲は、雛形のブックの中ではまだ無いシートを指すので、差し込むときに Excel が「外部ソースへのリンクを更新しますか」と聞いてきます。差し込む間だけ `Application.AskToUpdateLinks` を False にして、聞かれないようにしています (終わったら元に戻します)。差し込んだ後に、外部リンクは残りません。

### Demo

Demo (`Demo_ExcelInteractiveCanvas.bas`) は、どれも **アクティブなブック** に差し込みます。

- `Demo_InsertSampleCanvas`: モジュールの中に書いた小さな HTML (タブで切り替わるカード) を差し込みます。
- `Demo_InsertCanvasFromFile`: HTML ファイルを選んで差し込みます。拡張子を除いたファイル名が、キャンバスの名前になります。
- `Demo_InsertCanvasWithBinding`: HTML ファイルを選び、データ連携を付けて差し込みます。つなぐ名前と範囲は、モジュールの冒頭の定数 `BindingName` (既定 `sales`) と `BindingAddress` (既定 `キャンバス用サンプル!A1:F13`) です。ForAI の「時計と変更履歴」のような HTML 向けです。

### Demo (Flash)

`Demo_WebView2SheetFlash.bas` は、キャンバスの中で Flash (SWF) を動かす Demo です。\
Flash エミュレーター [Ruffle](https://ruffle.rs/) の本体と SWF を表のセルに置き、キャンバスへはデータ連携だけで渡します。\
もとは Office.js (DashboardClass) を CDP で動かしてキャンバスを作っていましたが、この Class で差し込むように変えました。CDP は使いません。

- 前提: データの枠を用意したブック `FlashPlayerBook.xlsx` (シート `Setting` の名前「SWFのURL」のセルと、シート `Data` の表 `FlashPlayerRuntime`・`SWFData`・`AddData`・`SaveData`) を開いておきます。
- 必要な Class: ExcelInteractiveCanvas.cls、CharacterCodeConversion.cls、Dictionary.cls。雛形は、Demo を入れたブックと同じフォルダーに置きます (モジュールの冒頭の `TemplateFolderPath` で変えられます)。
- 手順は、モジュールの冒頭に書いてあるとおりです (`Flash用Ruffle本体をシートに置く` → `Flash用SWFをシートに置く` → 必要なら追加データ → `Flashゲーム起動`)。

CDP で作っていたときとの違い:

| | CDP (Office.js) で作っていたとき | この Class で差し込むとき |
| --- | --- | --- |
| 準備 | Excel を CDP のポートを開けて起動し、コード エディターを開く | 雛形を置くだけ |
| 作り直し | 同じ名前のキャンバスを置き換える | **新しいキャンバスが入る** (`Flash (2)` のように付け直される)。古いものは手で消す |
| Ruffle を置き直したとき | SWF があれば、続けて作り直す | 表に置くだけ (`Flashゲーム起動` で差し込み直す) |
| Excel の生存確認 (3 秒返事がないとキャンバスを閉じる) | `StopHealthCheck` で止められた | 止められない (キャンバスの外側のページに手を入れる必要があり、CDP が要るため) |
| Web 版の生存確認を止める `Flash生存確認を止める_Web版` | あった | 外した |

- 差し込んだキャンバスは、最後のシート (VBA から見えるもの) の後ろに入ります。前に差し込んだキャンバスがあると、その前に入ります。

***

## 注意

- **差し込んだキャンバスは、VBA (COM) からは見えません。** `Sheets` にも `Charts` にも出てこず、`Sheets.Count` にも数えられません。名前の変更・削除・HTML の書き換えは、手作業か、Office.js (`workbook.dashboards`。DashboardClass など) で行ってください。
  - 同じ理由で、`Sheets.Copy` でキャンバスを別のブックへ運ぶこともできません (キャンバスだけ抜け落ちます)。
- **キャンバスの名前は、シート名と同じ決まりです** (31 文字まで、`: \ / ? * [ ]` は不可、最初と最後に `'` は不可)。決まりに合わないときは、差し込む前にエラーにします。
  - 同じ名前のシートがあると、Excel が `時計 (2)` のように付け直します。
- **データ連携 (binding) が 1 つも無いキャンバスは、Excel が受け付けません** (`Sheets.Add` がエラーになります)。DataBindings を省略したときは、何も指さない (`#REF!`) 連携 `unused` を入れます。
- 差し込んだキャンバスが、アクティブなシートになります。
- キャンバスを持っていない Excel では、「このビジュアルは、お使いのバージョンの Excel では利用できません」と表示されます。

### HTML を書くときの注意

- **幅はキャンバスいっぱい、高さは中身の高さで決まります。** `height:100%` や `100vh` では、画面いっぱいになりません。高さが要る HTML は、`height:640px` のように決めてください。
  - PowerPoint 版のような、`html` / `body` の大きさを直す処理 (FitToSlide) は入れていません。幅が 0 になる問題は、Excel では起きませんでした。
- Excel が保存し直すと、改行は CRLF にそろえられます (LF だけの改行も CRLF になります)。
- XML に入れられない制御文字 (タブ・改行以外の 0x00〜0x1F) は、取り除いて入れます。

***

## 雛形について

`InteractiveCanvasTemplate.xml` は、キャンバス 1 つ (グラフシート 1 枚) だけのブックを、Flat OPC と同じ形 (`pkg:package`) で書いたものです。部品は 11 個です。

| 目印 | 置き換えるもの |
| --- | --- |
| `{{CanvasName}}` | キャンバスの名前 (`xl/workbook.xml` のシート名) |
| `{{CanvasHtml}}` | HTML (`xl/charts/chartEx1.xml` の `<cx:artifact>` の中身) |
| `{{CanvasChartData}}` | 連携ごとの `<cx:data id="N"><cx:strDim type="cat"><cx:f>'シート'!$A$1:$F$13</cx:f>…` (`<cx:chartData>` の中身) |
| `{{CanvasBindings}}` | 連携ごとの `<cx:binding name="sales" id="N" type="cat" />` (`<cx:bindings>` の中身) |

`<cx:f>` に書いた範囲は、差し込むときに Excel が隠し名前 (`_xlchart.v7.N`) に置き換えます。Copilot や Office.js で作ったキャンバスと同じ形です。

- `[Content_Types].xml` は雛形に入れていません。Class が、各部品の `pkg:contentType` から作ります。
- 雛形は、Excel が保存したキャンバス入りのブックから、要る部品だけを残して手で組みました (作成者の名前などは入っていません)。

***

## 確かめたこと

Windows 版の Excel for Microsoft 365 (バージョン 16.0、ビルド 20808) で、xlflow で Class を読み込んだ Excel から VBA を動かし、CDP (ポート 9222) でキャンバスの中を見て確かめました (2026/12/14)。

- 新しいブックに、`Demo_InsertSampleCanvas`・HTML ファイル 2 つ・同じ名前のもう 1 つ、の 4 つを続けて差し込めること。確認の画面は出ず、同じ名前のものは `時計 (2)` になること
- 保存したブックの中の HTML が、元の HTML と同じであること (違うのは、改行が CRLF にそろうことと、制御文字を取り除くことだけ)
- 描画されること
  - サンプル: カードの文字が出て、ボタンを押すとカードが切り替わる
  - 記号の多い HTML (`\`・`"`・`&`・`<`・`>`・タブ・日本語・絵文字・BOM): 文字がそのまま出て、script も動く
  - ForAI の「クロックと時計」: 時計の canvas が 865 × 640 で描かれる (幅はキャンバスいっぱい、高さは HTML の 640px)
- `SaveAsXlsx` で書き出したファイル (VBA で組んだ zip) を、Excel でそのまま開けること
- キャンバスの名前に `/` を入れると、エラーで止まること
- データ連携
  - ForAI の「時計と変更履歴」に `sales` = `キャンバス用サンプル!A1:F13` を付けて差し込むと、「A1:F13(初期) → 13 行を取得」と表示されること。セル B2 を変えると `dataBindingKeyChanged` が届き、「B2(地域) 東 → 西」と記録されること
  - 範囲 (`'…'!B2:B5`)・テーブル名・名前の 3 つを付けたキャンバスで、`getDataBindingValue` が 3 つとも値を返すこと (テーブルは見出しを含む 3 行)
  - 無いシートの範囲を渡すとエラーで止まること。name が重なる (大文字・小文字の違いだけも含む) とエラーで止まること
  - 差し込んだブックに外部リンクが残らないこと
  - 「リンクを更新しますか」の画面が `AskToUpdateLinks = False` で出なくなることは、表示中の Excel で、Class と同じ手順を PowerShell から COM で行って確かめました (Class そのものを表示中の Excel で動かしてはいません)

- Flash の Demo (2026/12/14): 枠を用意したブック (表に仮のデータを 1 行ずつ) で `BuildFlashCanvas` を 2 回動かすと、キャンバス `Flash` と `Flash (2)` が入り、どちらにもデータ連携 5 つ (`save1`・`runtime1`・`swf1`・`add1`・`swfurl`) が表の範囲どおりに付き、HTML にキーの一覧が入ること (保存したブックの中を見て確認)
- Flash の Demo を、本物の Ruffle と SWF で動かすと、デスクトップ版と Web 版の両方で、データ連携で読み込んだ SWF が描かれること (2026/12/14)
- デスクトップ版で、ゲームを最後まで遊べて、セーブの書き出し (右の欄に「ゲームで更新」) と「表をコピー」ができること (2026/12/14)
- 「表をコピー」したセーブを表 SaveData に貼り、Web 版で開き直すと、そのセーブから始まること (遊び終えたステージの選択状況が残り、右の欄の出どころは「表と同じ」) (2026/12/14)

## まだ確かめていないこと


- Mac 版の Excel で開いたときの見え方
- 差し込んだキャンバスが、Office.js の `workbook.dashboards` に出てくるか (DashboardClass から操作できるか)
- テーブル名で連携したときの値の形が、Office.js (DashboardClass) で連携したときと同じか
- シート見出しからの、手作業での削除・名前の変更
- 大きな HTML (数 MB) を入れたときの速さ
