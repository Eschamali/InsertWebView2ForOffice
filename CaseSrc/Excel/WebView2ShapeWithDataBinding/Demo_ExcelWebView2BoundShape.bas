Attribute VB_Name = "Demo_ExcelWebView2BoundShape"
'***************************************************************************************************
'       自作の HTML を、ワークシートの上の「データ連携つきの HTML の図形」として差し込む Demo です(CDP は使いません)
'
'   ExcelWebView2BoundShape.cls で、雛形(WebView2ShapeWithDataBindingTemplate.xml)に HTML を埋め込んで xlsx に組み、
'   Sheets.Add の Type 引数に渡して、図形の載った新しいワークシートを、アクティブなブックに差し込みます。Office.js も CDP も使いません。
'
'       ・描画には、次のレジストリ(HKCU、管理者権限は不要)が要ります。入れたら Excel を開き直してください(2026/12/18 時点。試験中の機能です)
'           HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\ExternalFeatureOverrides\excel
'             Microsoft.Office.Chart.DashboardsFloating  = "true"   (ワークシートの上のキャンバスを描く)
'             Microsoft.Office.Chart.DashboardsWriteBack = "true"   (HTML からセルへ書き戻す。Demo_InsertBoundSampleShape の「書く」ボタン)
'       ・雛形は、このブックと同じフォルダーに置いてください(無ければ、ファイルを選ぶ画面が出ます)
'       ・差し込み先は、アクティブなブックです(このブックがアクティブなら、このブックに入ります)
'       ・必要な Class: ExcelWebView2BoundShape.cls、CharacterCodeConversion.cls、Dictionary.cls
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 設定 ■■■
'***************************************************************************************************
Private Const TemplateFileName As String = "WebView2ShapeWithDataBindingTemplate.xml"
Private Const TemplateFolderPath    As String = ""

'Demo_InsertBoundSampleShape で作るシートの名前(同じ名前があれば、後ろに (2) などを付けます)
Private Const SampleSheetName  As String = "データ連携の図形"

'Demo_InsertBoundShapeFromFile でつなぐ、データ連携の名前と範囲(name は HTML の getDataBindingValue('…') に合わせてください)
Private Const BindingName      As String = "sales"
Private Const BindingAddress   As String = "Sheet1!A1:B5"



'***************************************************************************************************
'                                   ■■■ Demo ■■■
'***************************************************************************************************
'* 機能　　：新しいシートに小さな表と、それを読む HTML の図形を置きます
'---------------------------------------------------------------------------------------------------
'* 機能説明：・データ連携 sales = 新しいシートの A1:B5(表)、memo = B8(メモ)
'            ・図形は、表を棒グラフにして、表を書き換えるとすぐに描き直します(dataBindingKeyChanged)
'            ・図形の「B8 に書く」ボタンで、HTML から B8 へ書き戻します(DashboardsWriteBack が要ります)
'***************************************************************************************************
Public Sub Demo_InsertBoundSampleShape()
    Dim Target As Workbook: Set Target = ActiveWorkbook
    If Target Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelWebView2BoundShape", "差し込み先のブックを開いて、アクティブにしてください"

    Dim SheetName As String: SheetName = UniqueSheetName(Target, SampleSheetName)

    'データ連携(キーが "name" と "address" の Dictionary の配列)。シート名を SheetName にすると、差し込む新しいシート自身を指せます
    Dim Bindings(1) As Dictionary
    Set Bindings(0) = New Dictionary: Bindings(0).Add "name", "sales": Bindings(0).Add "address", SheetName & "!A1:B5"
    Set Bindings(1) = New Dictionary: Bindings(1).Add "name", "memo": Bindings(1).Add "address", SheetName & "!B8"

    Dim Builder As ExcelWebView2BoundShape: Set Builder = New ExcelWebView2BoundShape
    Builder.TemplatePath = GetTemplatePath()

    Dim Placed As Shape
    Set Placed = Builder.InsertHtml(Target, SampleHtml(), SheetName, Bindings, , 420, 300, "データ連携の図形")

    '表とメモを書く(図形は、書いた時点で dataBindingKeyChanged を受け取って描き直します)
    Dim Sheet As Worksheet: Set Sheet = Placed.Parent
    Sheet.Range("A1:B1").Value = Array("品目", "数量")
    Sheet.Range("A2:B2").Value = Array("りんご", 120)
    Sheet.Range("A3:B3").Value = Array("みかん", 80)
    Sheet.Range("A4:B4").Value = Array("ぶどう", 45)
    Sheet.Range("A5:B5").Value = Array("もも", 95)
    Sheet.Range("A8").Value = "メモ"
    Sheet.Range("B8").Value = "図形の「B8 に書く」で書き換わります"

    '図形は表の右に置く
    Placed.Left = Sheet.Range("D2").Left
    Placed.Top = Sheet.Range("D2").Top

    Debug.Print "差し込みました: " & Target.Name & " / " & Sheet.Name & " / " & Placed.Name
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選び、データ連携を付けて差し込みます
'---------------------------------------------------------------------------------------------------
'* 機能説明：・つなぐ名前と範囲は、このモジュールの冒頭の BindingName / BindingAddress です
'            ・拡張子を除いたファイル名を、シートの名前にします(31 文字を超える分は切り、同じ名前があれば (2) などを付けます)
'            ・範囲のシートが差し込み先のブックに無いときは、エラーで止まります
'***************************************************************************************************
Public Sub Demo_InsertBoundShapeFromFile()
    Dim Target As Workbook: Set Target = ActiveWorkbook
    If Target Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelWebView2BoundShape", "差し込み先のブックを開いて、アクティブにしてください"

    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
    Bindings(0).Add "name", BindingName: Bindings(0).Add "address", BindingAddress

    Dim BaseName As String: BaseName = Mid$(HtmlPath, InStrRev(HtmlPath, "\") + 1)
    If InStrRev(BaseName, ".") > 0 Then BaseName = Left$(BaseName, InStrRev(BaseName, ".") - 1)
    Dim SheetName As String: SheetName = UniqueSheetName(Target, BaseName)

    Dim Builder As ExcelWebView2BoundShape: Set Builder = New ExcelWebView2BoundShape
    Builder.TemplatePath = GetTemplatePath()

    Dim Placed As Shape
    Set Placed = Builder.InsertHtmlFile(Target, CStr(HtmlPath), SheetName, Bindings)
    Debug.Print "差し込みました: " & Target.Name & " / " & SheetName & " / " & Placed.Name & " (" & BindingName & " = " & BindingAddress & ")"
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：雛形のフルパスを返します(このブックと同じフォルダーに無ければ、選んでもらいます)
'***************************************************************************************************
Private Function GetTemplatePath() As String
    Dim FullPath As String: FullPath = TemplateFolderPath & "\" & TemplateFileName
    If LenB(Dir$(FullPath)) > 0 Then
        GetTemplatePath = FullPath
        Exit Function
    End If

    Dim Picked As Variant
    Picked = Application.GetOpenFilename("雛形 (*.xml),*.xml", , TemplateFileName & " を選んでください")
    If VarType(Picked) = vbBoolean Then Err.Raise vbObjectError + 520, "Demo_ExcelWebView2BoundShape", "雛形が選ばれませんでした"
    GetTemplatePath = Picked
End Function

'***************************************************************************************************
'* 機能　　：ブックに無いシート名を返します(BaseName が使われていれば、後ろに " (2)" などを付けます)
'***************************************************************************************************
Private Function UniqueSheetName(TargetWorkbook As Workbook, ByVal BaseName As String) As String
    BaseName = Left$(BaseName, 31)
    Dim Candidate As String: Candidate = BaseName
    Dim Number As Long: Number = 1
    Do While SheetExists(TargetWorkbook, Candidate)
        Number = Number + 1
        Dim Suffix As String: Suffix = " (" & Number & ")"
        Candidate = Left$(BaseName, 31 - Len(Suffix)) & Suffix
    Loop
    UniqueSheetName = Candidate
End Function

Private Function SheetExists(TargetWorkbook As Workbook, ByVal SheetName As String) As Boolean
    Dim Sheet As Object
    For Each Sheet In TargetWorkbook.Sheets
        If StrComp(Sheet.Name, SheetName, vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next
End Function

'***************************************************************************************************
'* 機能　　：Demo 用の HTML を返します(sales を棒グラフにし、memo を読み書きします)
'---------------------------------------------------------------------------------------------------
'* 機能説明：・getDataBindingValue('__dash_snapshot_v1__:名前') で、値と版(sourceVersion)をまとめて読みます。
'              書き戻し(setDataBindingValue)には、その版が要ります
'            ・値(values)は、2 次元配列の JSON の文字列です(数値も文字列で入っています)
'* 注意事項：・図形の中身の高さが図形より低いときは、図形の下のほうが白いままになります
'***************************************************************************************************
Private Function SampleHtml() As String
    Dim H As String
    H = H & "<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "html,body{margin:0;background:#0f172a;color:#e2e8f0;font-family:'Yu Gothic UI','Segoe UI',sans-serif}" & vbLf
    H = H & "main{display:grid;gap:10px;padding:14px 18px}" & vbLf
    H = H & "h1{margin:0;font-size:18px;color:#38bdf8}" & vbLf
    H = H & ".row{display:grid;grid-template-columns:64px 1fr 48px;align-items:center;gap:8px;font-size:14px}" & vbLf
    H = H & ".bar{height:16px;border-radius:4px;background:#38bdf8}" & vbLf
    H = H & ".num{text-align:right;font-variant-numeric:tabular-nums}" & vbLf
    H = H & ".memo{display:flex;gap:6px}" & vbLf
    H = H & "input{flex:1;font:inherit;font-size:14px;padding:4px 8px;border-radius:6px;border:1px solid #475569;background:#1e293b;color:#e2e8f0}" & vbLf
    H = H & "button{font:inherit;font-size:14px;padding:4px 12px;border-radius:6px;border:1px solid #38bdf8;background:#38bdf8;color:#0f172a;cursor:pointer}" & vbLf
    H = H & "small{color:#94a3b8;font-size:12px}" & vbLf
    H = H & "</style></head><body><main>" & vbLf
    H = H & "<h1>データ連携の図形 (A1:B5 を読む)</h1>" & vbLf
    H = H & "<div id='bars'>読み込み中…</div>" & vbLf
    H = H & "<div class='memo'><input id='memo' aria-label='B8 のメモ'><button id='write'>B8 に書く</button></div>" & vbLf
    H = H & "<small id='status'>表やメモを書き換えると、ここもすぐに変わります</small>" & vbLf
    H = H & "</main><script>(function(){" & vbLf
    H = H & "function snap(name){return window.getDataBindingValue('__dash_snapshot_v1__:'+name);}" & vbLf
    H = H & "function rows(s){try{return JSON.parse(s.values);}catch(e){return [];}}" & vbLf
    H = H & "async function drawBars(){var s=await snap('sales');var r=rows(s).slice(1).filter(function(x){return x[0]!=='';});" & vbLf
    H = H & "var max=Math.max.apply(null,r.map(function(x){return Number(x[1])||0;}).concat([1]));var box=document.getElementById('bars');box.textContent='';" & vbLf
    H = H & "r.forEach(function(x){var d=document.createElement('div');d.className='row';var a=document.createElement('span');a.textContent=x[0];" & vbLf
    H = H & "var b=document.createElement('div');b.className='bar';b.style.width=Math.round((Number(x[1])||0)/max*100)+'%';" & vbLf
    H = H & "var c=document.createElement('span');c.className='num';c.textContent=x[1];d.append(a,b,c);box.append(d);});}" & vbLf
    H = H & "async function drawMemo(){var s=await snap('memo');var v=rows(s);var i=document.getElementById('memo');" & vbLf
    H = H & "if(document.activeElement!==i)i.value=(v[0]&&v[0][0])||'';}" & vbLf
    H = H & "document.getElementById('write').addEventListener('click',async function(){var st=document.getElementById('status');" & vbLf
    H = H & "var s=await snap('memo');var ok=await window.setDataBindingValue('memo',{type:'setBoundCell',newValues:document.getElementById('memo').value," & vbLf
    H = H & "sourceVersion:s.sourceVersion,sourceVersionLifetime:s.sourceVersionLifetime,writeId:'w'+Date.now()});" & vbLf
    H = H & "var a=await snap('memo');var w=a.lastWriteBack;" & vbLf
    H = H & "st.textContent=ok?'B8 に書きました':'書けませんでした: '+(w&&w.reason?w.reason.code+' '+w.reason.message:'DashboardsWriteBack が入っていないかもしれません');});" & vbLf
    H = H & "window.addEventListener('dataBindingKeyChanged',function(){drawBars();drawMemo();});" & vbLf
    H = H & "drawBars();drawMemo();" & vbLf
    H = H & "})();</script></body></html>"
    SampleHtml = H
End Function
