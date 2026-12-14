Attribute VB_Name = "Demo_PptInteractiveSlide"
'***************************************************************************************************
'               自作の HTML を、PowerPoint の「対話型スライド」として差し込む Demo です
'
'   PowerPointInteractiveSlide.cls で、雛形(InteractiveSlideTemplate.xml)に HTML を埋め込み、
'   Slides.InsertFromFile で、開いているプレゼンテーションの最後に差し込みます。Office.js も CDP も使いません。
'
'       ・雛形は、このブックと同じフォルダーに置いてください(無ければ、ファイルを選ぶ画面が出ます)
'       ・PowerPoint が起動していなければ起動し、プレゼンテーションが無ければ新しく作ります
'       ・描画されるのは、PowerPoint for Microsoft 365 だけのはずです(動きを確かめたのは Windows 版だけです。2026/12/14 時点)
'       ・必要な Class: PowerPointInteractiveSlide.cls、CharacterCodeConversion.cls
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 設定 ■■■
'***************************************************************************************************
Private Const TemplateFileName      As String = "InteractiveSlideTemplate.xml"
Private Const TemplateFolderPath    As String = ""



'***************************************************************************************************
'                                   ■■■ Demo ■■■
'***************************************************************************************************
'* 機能　　：このモジュールの中に書いた小さな HTML を差し込みます
'***************************************************************************************************
Public Sub Demo_InsertSampleHtml()
    Dim Presentation As Object: Set Presentation = GetTargetPresentation()

    Dim Builder As PowerPointInteractiveSlide: Set Builder = New PowerPointInteractiveSlide
    Builder.TemplatePath = GetTemplatePath()

    Dim Slide As Object
    Set Slide = Builder.InsertHtml(Presentation, SampleHtml(), "VBA から差し込んだ対話型スライド", _
                                   "3 つのボタンで、表示するカードを切り替えるサンプル", "{""tab"":0}")
    ShowSlide Slide
    Debug.Print "差し込みました: SlideID=" & Slide.SlideID & ", SlideIndex=" & Slide.SlideIndex
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選んで差し込みます。ほかの AI に作ってもらった HTML などをどうぞ
'---------------------------------------------------------------------------------------------------
'* 機能説明：続けて、サムネイル兼、印刷などで出す画像(PNG / JPEG、16:9)を選べます。キャンセルすると雛形の画像のままです
'***************************************************************************************************
Public Sub Demo_InsertHtmlFile()
    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Presentation As Object: Set Presentation = GetTargetPresentation()

    Dim ImagePath As Variant
    ImagePath = Application.GetOpenFilename("画像 (*.png;*.jpg;*.jpeg),*.png;*.jpg;*.jpeg", , _
                                            "サムネイルにする画像を選んでください(キャンセルで既定の画像)")

    Dim Builder As PowerPointInteractiveSlide: Set Builder = New PowerPointInteractiveSlide
    Builder.TemplatePath = GetTemplatePath()
    If VarType(ImagePath) = vbString Then Builder.ImagePath = ImagePath

    '拡張子を除いたファイル名を、タイトルにします
    Dim Title As String: Title = Mid$(HtmlPath, InStrRev(HtmlPath, "\") + 1)
    If InStrRev(Title, ".") > 0 Then Title = Left$(Title, InStrRev(Title, ".") - 1)

    Dim Slide As Object
    Set Slide = Builder.InsertHtmlFile(Presentation, CStr(HtmlPath), Title)
    ShowSlide Slide
    Debug.Print "差し込みました: SlideID=" & Slide.SlideID & ", SlideIndex=" & Slide.SlideIndex
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：差し込み先のプレゼンテーションを返します
'---------------------------------------------------------------------------------------------------
'* 機能説明：起動中の PowerPoint のアクティブなプレゼンテーション。無ければ PowerPoint を起動して、新しく作ります
'***************************************************************************************************
Private Function GetTargetPresentation() As Object
    Dim PptApp As Object
    On Error Resume Next
    Set PptApp = GetObject(, "PowerPoint.Application")
    On Error GoTo 0
    If PptApp Is Nothing Then Set PptApp = CreateObject("PowerPoint.Application")
    PptApp.Visible = True

    If PptApp.Presentations.Count = 0 Then
        Set GetTargetPresentation = PptApp.Presentations.Add(True)
        Exit Function
    End If

    On Error Resume Next
    Set GetTargetPresentation = PptApp.ActivePresentation
    On Error GoTo 0
    If GetTargetPresentation Is Nothing Then Set GetTargetPresentation = PptApp.Presentations(1)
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
    If VarType(Picked) = vbBoolean Then Err.Raise vbObjectError + 520, "Demo_PptInteractiveSlide", "雛形が選ばれませんでした"
    GetTemplatePath = Picked
End Function

'***************************************************************************************************
'* 機能　　：差し込んだスライドを表示します(表示すると、HTML が描画されます)
'***************************************************************************************************
Private Sub ShowSlide(Slide As Object)
    On Error Resume Next
    Slide.Application.ActiveWindow.View.GotoSlide Slide.SlideIndex
End Sub

'***************************************************************************************************
'* 機能　　：Demo 用の小さな HTML を返します
'---------------------------------------------------------------------------------------------------
'* 注意事項：・スクリプトは IIFE で包んでいます(差し替えのとき、同じ JS の環境に入れ直されるため)
'***************************************************************************************************
Private Function SampleHtml() As String
    Dim H As String
    H = H & "<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "html,body{margin:0;height:100%;background:#0f172a;color:#e2e8f0;font-family:'Yu Gothic UI','Segoe UI',sans-serif}" & vbLf
    H = H & "main{display:grid;grid-template-rows:auto 1fr;gap:24px;height:100%;box-sizing:border-box;padding:48px 64px}" & vbLf
    H = H & "h1{margin:0;font-size:40px}" & vbLf
    H = H & "nav{display:flex;gap:12px;margin-top:16px}" & vbLf
    H = H & "button{font:inherit;font-size:20px;padding:10px 24px;border-radius:999px;border:1px solid #475569;background:#1e293b;color:#e2e8f0;cursor:pointer}" & vbLf
    H = H & "button[aria-selected=true]{background:#38bdf8;border-color:#38bdf8;color:#0f172a}" & vbLf
    H = H & "section{background:#1e293b;border-radius:16px;padding:32px;font-size:24px;line-height:1.7}" & vbLf
    H = H & "</style></head><body><main>" & vbLf
    H = H & "<header><h1>VBA から差し込んだ対話型スライド</h1>" & vbLf
    H = H & "<nav role='tablist'><button role='tab' data-i='0'>しくみ</button><button role='tab' data-i='1'>手順</button><button role='tab' data-i='2'>注意</button></nav></header>" & vbLf
    H = H & "<section id='card' role='tabpanel' aria-live='polite'></section>" & vbLf
    H = H & "</main><script>(function(){" & vbLf
    H = H & "var cards=[" & vbLf
    H = H & "'Copilot の対話型スライドと同じ「Copilot Content Block」に、自作の HTML を入れています。'," & vbLf
    H = H & "'雛形(Flat OPC の XML)に HTML を埋め込み、VBA の Slides.InsertFromFile で差し込みました。'," & vbLf
    H = H & "'印刷・PDF・スマートフォンでは、雛形の代わりの画像が表示されます。']" & vbLf
    H = H & "var tabs=document.querySelectorAll('button'),card=document.getElementById('card');" & vbLf
    H = H & "function show(i){tabs.forEach(function(t,j){t.setAttribute('aria-selected',String(i===j));});card.textContent=cards[i];}" & vbLf
    H = H & "tabs.forEach(function(t){t.addEventListener('click',function(){show(Number(t.dataset.i));});});" & vbLf
    H = H & "show(0);" & vbLf
    H = H & "})();</script></body></html>"
    SampleHtml = H
End Function
