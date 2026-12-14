Attribute VB_Name = "Demo_ExcelWebView2Shape"
'***************************************************************************************************
'          自作の HTML を、Excel のシートの上に「HTML の図形」として差し込む Demo です(CDP は使いません)
'
'   ExcelWebView2Shape.cls で、雛形(WebView2ShapeTemplate.xml)に HTML を埋め込んで xlsx に組み、
'   Sheets.Add の Type 引数に渡して差し込みます。Office.js も CDP も使いません。
'   図形の中身は、PowerPoint の対話型スライドと同じ部品(Copilot の Content Block アドイン)が描きます。
'
'       ・雛形は、このブックと同じフォルダーに置いてください(無ければ、ファイルを選ぶ画面が出ます)
'       ・差し込み先は、アクティブなシートの、選んでいるセルの位置です(Demo_InsertShapeAsSheet だけは、新しいシート)
'       ・描画されるのは、Content Block が使える Excel for Microsoft 365 だけのはずです(動きを確かめたのは Windows 版だけです。2026/12/14 時点)
'       ・HTML からセルは読めず、書けません。見せるだけの図形です
'       ・Demo_InsertSampleShape と Demo_InsertShapeFromFile は、クリップボードを使います(それまで入っていたものは消えます)
'       ・必要な Class: ExcelWebView2Shape.cls、CharacterCodeConversion.cls
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 設定 ■■■
'***************************************************************************************************
Private Const TemplateFileName As String = "WebView2ShapeTemplate.xml"
Private Const TemplateFolderPath    As String = ""

'図形の大きさ(ポイント)
Private Const ShapeWidth       As Single = 480
Private Const ShapeHeight      As Single = 320



'***************************************************************************************************
'                                   ■■■ Demo ■■■
'***************************************************************************************************
'* 機能　　：このモジュールの中に書いた小さな HTML を、選んでいるセルの位置に差し込みます
'***************************************************************************************************
Public Sub Demo_InsertSampleShape()
    Dim TargetCell As Range: Set TargetCell = GetTargetCell()

    Dim Builder As ExcelWebView2Shape: Set Builder = New ExcelWebView2Shape
    Builder.TemplatePath = GetTemplatePath()

    Dim Inserted As Shape
    Set Inserted = Builder.InsertHtml(TargetCell, SampleHtml(), ShapeWidth, ShapeHeight, "VBAから差し込んだHTML図形")
    Debug.Print "差し込みました: " & TargetCell.Worksheet.Name & "!" & Inserted.TopLeftCell.Address(False, False) & " / " & Inserted.Name
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選んで、選んでいるセルの位置に差し込みます。ほかの AI に作ってもらった HTML などをどうぞ
'---------------------------------------------------------------------------------------------------
'* 機能説明：拡張子を除いたファイル名を、図形の名前にします
'***************************************************************************************************
Public Sub Demo_InsertShapeFromFile()
    Dim TargetCell As Range: Set TargetCell = GetTargetCell()

    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Builder As ExcelWebView2Shape: Set Builder = New ExcelWebView2Shape
    Builder.TemplatePath = GetTemplatePath()

    Dim Inserted As Shape
    Set Inserted = Builder.InsertHtmlFile(TargetCell, CStr(HtmlPath), ShapeWidth, ShapeHeight, BaseName(CStr(HtmlPath)))
    Debug.Print "差し込みました: " & TargetCell.Worksheet.Name & "!" & Inserted.TopLeftCell.Address(False, False) & " / " & Inserted.Name
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選んで、HTML の図形が 1 つ載った新しいシートとして差し込みます(クリップボードを使いません)
'---------------------------------------------------------------------------------------------------
'* 機能説明：拡張子を除いたファイル名を、シートと図形の名前にします(シートの名前は 31 文字を超える分を切ります)
'***************************************************************************************************
Public Sub Demo_InsertShapeAsSheet()
    Dim Target As Workbook: Set Target = ActiveWorkbook
    If Target Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelWebView2Shape", "差し込み先のブックを開いて、アクティブにしてください"

    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Builder As ExcelWebView2Shape: Set Builder = New ExcelWebView2Shape
    Builder.TemplatePath = GetTemplatePath()

    Dim Name As String: Name = BaseName(CStr(HtmlPath))
    Dim Inserted As Shape
    Set Inserted = Builder.InsertHtmlFileAsSheet(Target, CStr(HtmlPath), Left$(Name, 31), , ShapeWidth, ShapeHeight, Name)
    Debug.Print "差し込みました: " & Inserted.Parent.Name & " / " & Inserted.Name
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：差し込む位置(アクティブなシートの、アクティブセル)を返します
'***************************************************************************************************
Private Function GetTargetCell() As Range
    If ActiveSheet Is Nothing Then Err.Raise vbObjectError + 521, "Demo_ExcelWebView2Shape", "差し込み先のブックを開いて、ワークシートをアクティブにしてください"
    If TypeName(ActiveSheet) <> "Worksheet" Then Err.Raise vbObjectError + 522, "Demo_ExcelWebView2Shape", "ワークシートをアクティブにしてください"
    If ActiveCell Is Nothing Then Err.Raise vbObjectError + 523, "Demo_ExcelWebView2Shape", "差し込む位置のセルを選んでください"
    Set GetTargetCell = ActiveCell
End Function

'***************************************************************************************************
'* 機能　　：フルパスから、拡張子を除いたファイル名を返します
'***************************************************************************************************
Private Function BaseName(ByVal FullPath As String) As String
    Dim Name As String: Name = Mid$(FullPath, InStrRev(FullPath, "\") + 1)
    If InStrRev(Name, ".") > 0 Then Name = Left$(Name, InStrRev(Name, ".") - 1)
    BaseName = Name
End Function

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
    If VarType(Picked) = vbBoolean Then Err.Raise vbObjectError + 520, "Demo_ExcelWebView2Shape", "雛形が選ばれませんでした"
    GetTemplatePath = Picked
End Function

'***************************************************************************************************
'* 機能　　：Demo 用の小さな HTML を返します(押すと時刻が変わるボタンと、タブ)
'***************************************************************************************************
Private Function SampleHtml() As String
    Dim H As String
    H = H & "<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "html,body{margin:0;background:#0f172a;color:#e2e8f0;font-family:'Yu Gothic UI','Segoe UI',sans-serif}" & vbLf
    H = H & "main{box-sizing:border-box;height:100%;display:grid;grid-template-rows:auto auto 1fr;gap:16px;padding:24px 28px}" & vbLf
    H = H & "h1{margin:0;font-size:24px}" & vbLf
    H = H & "nav{display:flex;gap:10px}" & vbLf
    H = H & "button{font:inherit;font-size:15px;padding:6px 16px;border-radius:999px;border:1px solid #475569;background:#1e293b;color:#e2e8f0;cursor:pointer}" & vbLf
    H = H & "button[aria-selected=true]{background:#38bdf8;border-color:#38bdf8;color:#0f172a}" & vbLf
    H = H & "section{background:#1e293b;border-radius:14px;padding:20px;font-size:16px;line-height:1.7}" & vbLf
    H = H & "</style></head><body><main>" & vbLf
    H = H & "<h1>VBA から差し込んだ HTML の図形</h1>" & vbLf
    H = H & "<nav role='tablist'><button role='tab' data-i='0'>しくみ</button><button role='tab' data-i='1'>手順</button><button role='tab' data-i='2'>注意</button></nav>" & vbLf
    H = H & "<section id='card' role='tabpanel' aria-live='polite'></section>" & vbLf
    H = H & "</main><script>(function(){" & vbLf
    H = H & "var cards=[" & vbLf
    H = H & "'この図形は、Bing マップなどと同じコンテンツ アドインです。PowerPoint の対話型スライドと同じ部品(Content Block)が、自作の HTML を描いています。'," & vbLf
    H = H & "'雛形に HTML を埋め込んで xlsx(無圧縮の zip)に組み、Sheets.Add の Type 引数で梱包用のシートごと差し込んでから、図形だけをこのシートへ移しました。'," & vbLf
    H = H & "'HTML からセルは読めず、書けません。見せるだけの図形です。描画には Microsoft のサーバーのページを使うので、オフラインでは描かれません。']" & vbLf
    H = H & "var tabs=document.querySelectorAll('button'),card=document.getElementById('card');" & vbLf
    H = H & "function show(i){tabs.forEach(function(t,j){t.setAttribute('aria-selected',String(i===j));});card.textContent=cards[i];}" & vbLf
    H = H & "tabs.forEach(function(t){t.addEventListener('click',function(){show(Number(t.dataset.i));});});" & vbLf
    H = H & "show(0);" & vbLf
    H = H & "})();</script></body></html>"
    SampleHtml = H
End Function
