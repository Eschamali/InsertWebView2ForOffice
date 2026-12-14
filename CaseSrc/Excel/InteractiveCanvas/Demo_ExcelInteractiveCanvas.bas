Attribute VB_Name = "Demo_ExcelInteractiveCanvas"
'***************************************************************************************************
'               自作の HTML を、Excel の「キャンバス」として差し込む Demo です(CDP は使いません)
'
'   ExcelInteractiveCanvas.cls で、雛形(InteractiveCanvasTemplate.xml)に HTML を埋め込んで xlsx に組み、
'   Sheets.Add の Type 引数に渡して、アクティブなブックに差し込みます。Office.js も CDP も使いません。
'
'       ・雛形は、このブックと同じフォルダーに置いてください(無ければ、ファイルを選ぶ画面が出ます)
'       ・差し込み先は、アクティブなブックです(このブックがアクティブなら、このブックに入ります)
'       ・描画されるのは、キャンバスを持っている Excel for Microsoft 365 だけのはずです(動きを確かめたのは Windows 版だけです。2026/12/14 時点)
'       ・差し込んだキャンバスは、VBA からは見えません(消す・名前を変えるときは、手作業か、Office.js の workbook.dashboards で)
'       ・必要な Class: ExcelInteractiveCanvas.cls、CharacterCodeConversion.cls、Dictionary.cls(Demo_InsertCanvasWithBinding だけ)
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 設定 ■■■
'***************************************************************************************************
Private Const TemplateFileName As String = "InteractiveCanvasTemplate.xml"
Private Const TemplateFolderPath    As String = ""

'Demo_InsertCanvasWithBinding でつなぐ、データ連携の名前と範囲(name は HTML の getDataBindingValue('…') に合わせてください)
Private Const BindingName      As String = "sales"
Private Const BindingAddress   As String = "キャンバス用サンプル!A1:F13"



'***************************************************************************************************
'                                   ■■■ Demo ■■■
'***************************************************************************************************
'* 機能　　：このモジュールの中に書いた小さな HTML を差し込みます
'***************************************************************************************************
Public Sub Demo_InsertSampleCanvas()
    Dim Target As Workbook: Set Target = ActiveWorkbook
    If Target Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelInteractiveCanvas", "差し込み先のブックを開いて、アクティブにしてください"

    Dim Builder As ExcelInteractiveCanvas: Set Builder = New ExcelInteractiveCanvas
    Builder.TemplatePath = GetTemplatePath()

    Builder.InsertHtml Target, SampleHtml(), "VBAから差し込んだキャンバス"
    Debug.Print "差し込みました: " & Target.Name
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選んで差し込みます。ほかの AI に作ってもらった HTML などをどうぞ
'---------------------------------------------------------------------------------------------------
'* 機能説明：拡張子を除いたファイル名を、キャンバスの名前にします(31 文字を超える分は切ります)
'***************************************************************************************************
Public Sub Demo_InsertCanvasFromFile()
    Dim Target As Workbook: Set Target = ActiveWorkbook
    If Target Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelInteractiveCanvas", "差し込み先のブックを開いて、アクティブにしてください"

    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Builder As ExcelInteractiveCanvas: Set Builder = New ExcelInteractiveCanvas
    Builder.TemplatePath = GetTemplatePath()

    Dim CanvasName As String: CanvasName = Mid$(HtmlPath, InStrRev(HtmlPath, "\") + 1)
    If InStrRev(CanvasName, ".") > 0 Then CanvasName = Left$(CanvasName, InStrRev(CanvasName, ".") - 1)
    CanvasName = Left$(CanvasName, 31)

    Builder.InsertHtmlFile Target, CStr(HtmlPath), CanvasName
    Debug.Print "差し込みました: " & Target.Name & " / " & CanvasName
End Sub



'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選び、データ連携を付けて差し込みます
'---------------------------------------------------------------------------------------------------
'* 機能説明：・つなぐ名前と範囲は、このモジュールの冒頭の BindingName / BindingAddress です
'              (ForAI の「時計と変更履歴」のように、getDataBindingValue('sales') と dataBindingKeyChanged を使う HTML 向け)
'            ・範囲のシートが差し込み先のブックに無いときは、エラーで止まります
'***************************************************************************************************
Public Sub Demo_InsertCanvasWithBinding()
    Dim Target As Workbook: Set Target = ActiveWorkbook
    If Target Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelInteractiveCanvas", "差し込み先のブックを開いて、アクティブにしてください"

    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    'データ連携(キーが "name" と "address" の Dictionary の配列)
    Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
    Bindings(0).Add "name", BindingName: Bindings(0).Add "address", BindingAddress

    Dim Builder As ExcelInteractiveCanvas: Set Builder = New ExcelInteractiveCanvas
    Builder.TemplatePath = GetTemplatePath()

    Dim CanvasName As String: CanvasName = Mid$(HtmlPath, InStrRev(HtmlPath, "\") + 1)
    If InStrRev(CanvasName, ".") > 0 Then CanvasName = Left$(CanvasName, InStrRev(CanvasName, ".") - 1)
    CanvasName = Left$(CanvasName, 31)

    Builder.InsertHtmlFile Target, CStr(HtmlPath), CanvasName, Bindings
    Debug.Print "差し込みました: " & Target.Name & " / " & CanvasName & " (" & BindingName & " = " & BindingAddress & ")"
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
    If VarType(Picked) = vbBoolean Then Err.Raise vbObjectError + 520, "Demo_ExcelInteractiveCanvas", "雛形が選ばれませんでした"
    GetTemplatePath = Picked
End Function

'***************************************************************************************************
'* 機能　　：Demo 用の小さな HTML を返します
'---------------------------------------------------------------------------------------------------
'* 注意事項：・キャンバスの高さは、中身の高さに合わせて決まります(height:100% や 100vh で画面いっぱいにはなりません)
'***************************************************************************************************
Private Function SampleHtml() As String
    Dim H As String
    H = H & "<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "html,body{margin:0;background:#0f172a;color:#e2e8f0;font-family:'Yu Gothic UI','Segoe UI',sans-serif}" & vbLf
    H = H & "main{display:grid;gap:24px;padding:40px 56px}" & vbLf
    H = H & "h1{margin:0;font-size:32px}" & vbLf
    H = H & "nav{display:flex;gap:12px;margin-top:16px}" & vbLf
    H = H & "button{font:inherit;font-size:18px;padding:8px 20px;border-radius:999px;border:1px solid #475569;background:#1e293b;color:#e2e8f0;cursor:pointer}" & vbLf
    H = H & "button[aria-selected=true]{background:#38bdf8;border-color:#38bdf8;color:#0f172a}" & vbLf
    H = H & "section{background:#1e293b;border-radius:16px;padding:28px;font-size:20px;line-height:1.7;min-height:120px}" & vbLf
    H = H & "</style></head><body><main>" & vbLf
    H = H & "<header><h1>VBA から差し込んだキャンバス</h1>" & vbLf
    H = H & "<nav role='tablist'><button role='tab' data-i='0'>しくみ</button><button role='tab' data-i='1'>手順</button><button role='tab' data-i='2'>注意</button></nav></header>" & vbLf
    H = H & "<section id='card' role='tabpanel' aria-live='polite'></section>" & vbLf
    H = H & "</main><script>(function(){" & vbLf
    H = H & "var cards=[" & vbLf
    H = H & "'キャンバスの器はグラフシートです。その中の新しい形式のグラフ(chartEx)に、自作の HTML を入れています。'," & vbLf
    H = H & "'雛形に HTML を埋め込んで xlsx(無圧縮の zip)に組み、VBA の Sheets.Add の Type 引数に渡して差し込みました。'," & vbLf
    H = H & "'差し込んだキャンバスは、VBA の Sheets には出てきません。消す・名前を変えるときは、手作業か、Office.js(workbook.dashboards)で行ってください。']" & vbLf
    H = H & "var tabs=document.querySelectorAll('button'),card=document.getElementById('card');" & vbLf
    H = H & "function show(i){tabs.forEach(function(t,j){t.setAttribute('aria-selected',String(i===j));});card.textContent=cards[i];}" & vbLf
    H = H & "tabs.forEach(function(t){t.addEventListener('click',function(){show(Number(t.dataset.i));});});" & vbLf
    H = H & "show(0);" & vbLf
    H = H & "})();</script></body></html>"
    SampleHtml = H
End Function
