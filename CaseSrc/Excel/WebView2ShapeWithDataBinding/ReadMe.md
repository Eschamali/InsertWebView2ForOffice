# WebView2ShapeWithDataBinding (データ連携つきの HTML の図形を、VBA だけで差し込む)

自作の HTML を、Excel の **ワークシートの上の図形** として差し込み、**セルを読んで、書ける** ようにする試作です。\
中身は [InteractiveCanvas](../InteractiveCanvas/ReadMe.md) のキャンバス (chartEx の `<cx:dashboard>`) と同じで、置き場所だけを「グラフシート」から「ワークシートの上の図形」に変えています。VBA の標準メソッドだけで差し込みます (Office.js も CDP も使いません)。

> \[!WARNING]
> **Excel の機能フラグ (レジストリ) を入れないと描画されません。Microsoft が公開していない、試験中の機能を手で開けて使います (2026/12/18 時点)。**\
> Windows 版の Excel for Microsoft 365 でだけ確かめました。Office 側の更新で、動かなくなる場合があります。試すのは自己責任でお願いします。

***

## [WebView2Shape](../WebView2Shape/ReadMe.md) との違い

| | WebView2Shape | この試作 |
| --- | --- | --- |
| 図形の中身 | Copilot の Content Block アドイン (`fa000000210`) | キャンバスと同じ chartEx の `<cx:dashboard>` |
| セルを読む | できない | **できる** (`getDataBindingValue`。変わると `dataBindingKeyChanged`) |
| セルに書く | できない | **セル 1 つならできる** (`setDataBindingValue`。もう 1 つフラグが要る) |
| 置ける場所 | 今あるシートの好きな場所 (コピー&貼り付け) | **新しいワークシートだけ** (貼り付けられないため) |
| 機能フラグ | 要らない | 要る |

***

## 機能フラグ

`HKCU` に入れるので、管理者権限は要りません。入れたら Excel を開き直してください。

```powershell
$Key = 'HKCU:\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel'
New-Item -Path $Key -Force | Out-Null
New-ItemProperty -Path $Key -Name 'Microsoft.Office.Chart.DashboardsFloating' -Value 'true' -PropertyType String -Force
New-ItemProperty -Path $Key -Name 'Microsoft.Office.Chart.DashboardsWriteBack' -Value 'true' -PropertyType String -Force
```

| フラグ | 役目 | 入れないと |
| --- | --- | --- |
| `Microsoft.Office.Chart.DashboardsFloating` | ワークシートの上のキャンバスを描く | 「このビジュアルは、お使いのバージョンの Excel では利用できません」と出る |
| `Microsoft.Office.Chart.DashboardsWriteBack` | HTML からセルへ書き戻す | 書き戻しが `rejected` (code 2) になる。読むだけなら要らない |

> \[!NOTE]
> 頭は `Microsoft.Office.Excel.` ではなく **`Microsoft.Office.Chart.`** です。違う頭で入れても、何も言われずに無視されます。\
> 本当の名前は、`%LOCALAPPDATA%\Microsoft\Office\OTele\excel.exe.db` (Excel が問い合わせたフラグの記録) で分かりました。

外すときは、次のとおりです。

```powershell
$Key = 'HKCU:\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel'
Remove-ItemProperty -Path $Key -Name 'Microsoft.Office.Chart.DashboardsFloating', 'Microsoft.Office.Chart.DashboardsWriteBack'
```

***

## ファイル構成

```
WebView2ShapeWithDataBinding/
├── ReadMe.md
├── ExcelWebView2BoundShape.cls                ← 差し込む Class
├── Demo_ExcelWebView2BoundShape.bas           ← Demo
└── WebView2ShapeWithDataBindingTemplate.xml   ← 雛形 (図形 1 つだけのブックを、テキストの XML にしたもの)
```

ほかに、リポジトリの `src/classes` の **CharacterCodeConversion.cls** と **Dictionary.cls** が要ります。\
雛形は、Demo を入れたブックと同じフォルダーに置いてください (無ければ、ファイルを選ぶ画面が出ます)。

> \[!NOTE]
> VBA のモジュール名は 31 文字までなので、Class と Demo の名前は、フォルダー名より短い `ExcelWebView2BoundShape` にしています。\
> Demo のマクロも、[WebView2Shape](../WebView2Shape/ReadMe.md) の Demo と同じブックに入れてもぶつからないよう、`Demo_InsertBound…` にしています。

***

## 仕組み

### キャンバスとの違いは、置き場所だけ

雛形は、[InteractiveCanvas](../InteractiveCanvas/ReadMe.md) の雛形の次の所だけを変えたものです。

| | キャンバス | この試作 |
| --- | --- | --- |
| シート | グラフシート (`xl/chartsheets/sheet1.xml`) | ワークシート (`xl/worksheets/sheet1.xml`) |
| 図形の位置 | `xdr:absoluteAnchor` (シート全体) | `xdr:twoCellAnchor` (B2〜I20。差し込んだあとに VBA で大きさを整える) |
| 目印 | `{{CanvasName}}` | `{{SheetName}}`・`{{ShapeName}}`・`{{AltText}}` |

HTML (`{{CanvasHtml}}`) とデータ連携 (`{{CanvasChartData}}`・`{{CanvasBindings}}`) の入れ方は、キャンバスと同じです。

### 差し込み方

1. 雛形の目印を置き換え、部品に分けて、無圧縮の zip (xlsx) に組み、`%TEMP%` に書き出す (キャンバスと同じ)
2. `Workbook.Sheets.Add Type:=一時ファイル` で、**図形の載ったワークシートごと** 差し込む
3. 図形を B2 に置き、大きさを整えて、一時ファイルを消す

### 今あるシートには置けない

WebView2Shape と同じく「梱包用のシートを入れて、図形をコピーして貼り付ける」方法を試しましたが、この図形は貼り付けられませんでした (2026/12/18)。

| 試したこと | 結果 |
| --- | --- |
| `Shape.Copy` → `Worksheet.Paste` | 貼り付け先の図形は 0 個のまま |
| `Shape.Select` → `Selection.Copy` → `Paste` / `PasteSpecial` | 同じ |
| `Shape.Cut` | エラー (「指定された値は境界を超えています」) |

そのため、この Class は図形の載った **新しいワークシート** として差し込みます。そのシートは普通のワークシートなので、表を書いたり、ほかのシートを参照したりできます。

***

## 使い方

```vba
Dim Builder As ExcelWebView2BoundShape
Set Builder = New ExcelWebView2BoundShape
Builder.TemplatePath = ThisWorkbook.Path & "\WebView2ShapeWithDataBindingTemplate.xml"

'データ連携 (キーが "name" と "address" の Dictionary の配列)
Dim Bindings(1) As Dictionary
Set Bindings(0) = New Dictionary: Bindings(0).Add "name", "sales": Bindings(0).Add "address", "売上!A1:B13"     'ほかのシート
Set Bindings(1) = New Dictionary: Bindings(1).Add "name", "memo": Bindings(1).Add "address", "グラフ!B20"      '差し込む新しいシート自身

'HTML の図形が 1 つ載った、新しいシート「グラフ」を差し込む (返り値は図形)
Dim Placed As Shape
Set Placed = Builder.InsertHtmlFile(ActiveWorkbook, "C:\work\chart.html", "グラフ", Bindings, , 480, 320)
Placed.Left = Placed.Parent.Range("D2").Left   '位置は Shape から変えられます
```

| メンバー | 内容 |
| --- | --- |
| `TemplatePath` | 雛形のフルパス。Let した時点で読み込み、目印が欠けていたらエラーにします |
| `InsertHtml(Workbook, HtmlText, [SheetName], [DataBindings], [AfterSheet], [Width], [Height], [ShapeName], [AltText])` | HTML の図形が 1 つ載った新しいワークシートを差し込み、図形 (Shape) を返します。図形は B2 に置きます |
| `InsertHtmlFile(Workbook, HtmlPath, …)` | HTML ファイル (UTF-8、BOM はあってもなくても可) を、↑と同じく差し込みます |
| `SaveAsXlsx(HtmlText, SavePath, [SheetName], [DataBindings], [SourceWorkbook], [ShapeName], [AltText])` | 差し込む代わりに、図形 1 つだけのブックを書き出します (確認用) |

### データ連携 (DataBindings)

[InteractiveCanvas](../InteractiveCanvas/ReadMe.md#データ連携-databindings) と同じ形です。違うのは次の 1 点です。

- **シート名を `SheetName` (差し込む新しいシートの名前) にすると、そのシート自身のセルを指せます。** 差し込む前はまだ無いシートなので、この範囲だけは確かめずにそのまま入れます。
  - そのため、差し込み先に同じ名前のシートがあるときは、エラーにします (Excel が「名前 (2)」に付け直すと、どちらのシートを指すのか分からなくなるため)。

### HTML から読む・書く

キャンバスと同じ関数が使えます。名前の頭に `__dash_snapshot_v1__:` を付けて読むと、値と一緒に「版」が返ります。書き戻しには、その版が要ります。

```js
const s = await window.getDataBindingValue('__dash_snapshot_v1__:memo');
// s = { protocol: 1, values: '[["メモ"]]', sourceVersion: '3', sourceVersionLifetime: '{…}', lastWriteBack?: {…} }

const ok = await window.setDataBindingValue('memo', {
  type: 'setBoundCell', newValues: '新しいメモ',
  sourceVersion: s.sourceVersion, sourceVersionLifetime: s.sourceVersionLifetime, writeId: 'w' + Date.now()
});
// 結果の理由は、もう一度読んだときの lastWriteBack に入ります

window.addEventListener('dataBindingKeyChanged', () => { /* セルが変わった */ });
```

- 書けるのは、**セル 1 つにつないだ連携だけ** です。範囲につないだ連携に書くと `rejected` (code 2) になります。値が `=` で始まると code 1、版が古いと code 4 です。
- **読み取り専用で開いたブックでは書けません** (code 7。「The workbook is read-only…」)。
- `getDataBindingKeys()` は、すべての連携を返すとは限りません (値が変わった連携だけのことがありました)。名前を指定して読んでください。
- 図形の中身の高さが図形より低いときは、図形の下のほうが白いままになります (キャンバスと同じで、中身の高さに合わせて描かれます)。

### Demo

Demo (`Demo_ExcelWebView2BoundShape.bas`) は、どれも **アクティブなブック** に差し込みます。

- `Demo_InsertBoundSampleShape`: 新しいシート「データ連携の図形」に小さな表 (A1:B5) とメモ (B8) を書き、それを読む図形を D2 に置きます。
  - 図形は、表を棒グラフにします。表を書き換えると、すぐに描き直します。
  - 図形の入力欄に書いて「B8 に書く」を押すと、B8 に書き戻します (`DashboardsWriteBack` が要ります)。
- `Demo_InsertBoundShapeFromFile`: HTML ファイルを選び、データ連携を付けて差し込みます。つなぐ名前と範囲は、モジュールの冒頭の定数 `BindingName` (既定 `sales`) と `BindingAddress` (既定 `Sheet1!A1:B5`) です。

***

## 確かめたこと (2026/12/18、Windows 版 Excel for Microsoft 365)

| 確かめたこと | 結果 |
| --- | --- |
| `Demo_InsertBoundSampleShape` を xlflow で実行 | シートが 1 枚増え、A1:B5・B8 に値、図形が D2 に。連携は隠し名前 `_xlchart.v7.0` = `データ連携の図形!$A$1:$B$5`、`_xlchart.v7.1` = `データ連携の図形!$B$8` になった。外部リンクは残らない |
| その結果のブックを、フラグを入れた Excel で開く | 図形が描画され、棒グラフに表の値が出た |
| 表の B3 を 80 → 200 に変える | 図形の棒グラフが、すぐに描き直された |
| 図形の「B8 に書く」 | B8 が書き換わった (読み取り専用で開いたときは code 7 で断られた) |
| ほかのシート (`Sheet1!$B$2`) につないだ連携 | 読めた。書き戻しも `applied` |
| 差し込み先に同じ名前のシートがある / 連携のシートが無い | どちらもエラーになり、シートは増えなかった |
| 図形の `Left` / `Top` / `Width` / `Height` を変える | 変えられた |
| Office.js の `workbook.dashboards` | この図形は出てこない。`worksheet.shapes` では種類 `Unsupported` |

試験に使ったファイル (雛形を作るスクリプトなど) は、`Build/XlFloatCanvas` と `Build/XlEmbedCanvas` にあります。
