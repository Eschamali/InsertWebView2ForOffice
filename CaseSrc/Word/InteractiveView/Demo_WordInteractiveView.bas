Attribute VB_Name = "Demo_WordInteractiveView"
'***************************************************************************************************
'               自作の HTML を、Word の「対話型ビュー」(対話型キャンバス) として差し込む Demo です
'
'   WordInteractiveView.cls で、雛形(InteractiveViewTemplate.xml)に HTML を埋め込み、
'   Range.InsertFile で、開いている文書に差し込みます。Copilot も Office.js も CDP も使いません。
'
'       ・雛形は、このブックと同じフォルダーに置いてください(無ければ、ファイルを選ぶ画面が出ます)
'       ・Word が起動していなければ起動し、文書が無ければ新しく作ります
'       ・描画されるのは、Word 本体の機能フラグが入っている Word だけです(ReadMe.md を参照。2026/12/18 時点)
'       ・差し込んだら、Word のリボンの「対話型キャンバス」タブを開いてください
'       ・必要な Class: WordInteractiveView.cls、CharacterCodeConversion.cls
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                                   ■■■ 設定 ■■■
'***************************************************************************************************
Private Const TemplateFileName      As String = "InteractiveViewTemplate.xml"
Private Const TemplateFolderPath    As String = ""



'***************************************************************************************************
'                                   ■■■ Demo ■■■
'***************************************************************************************************
'* 機能　　：開いている文書の見出しと文字数を、VBA で HTML に埋め込んで差し込みます
'---------------------------------------------------------------------------------------------------
'* 機能説明：・HTML は差し込んだ時点の内容で固定です。文書を直したら、もう一度実行すると置き換わります
'***************************************************************************************************
Public Sub Demo_InsertDocumentSummary()
    Dim Document As Object: Set Document = GetTargetDocument()

    Dim View As WordInteractiveView: Set View = New WordInteractiveView
    View.TemplatePath = GetTemplatePath()
    View.InsertHtml Document, SummaryHtml(Document)
    Debug.Print "差し込みました: " & Document.Name & "(「対話型キャンバス」タブを開いてください)"
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を選んで差し込みます。ほかの AI に作ってもらった HTML などをどうぞ
'***************************************************************************************************
Public Sub Demo_InsertHtmlFile()
    Dim HtmlPath As Variant
    HtmlPath = Application.GetOpenFilename("HTML ファイル (*.html;*.htm),*.html;*.htm", , "差し込む HTML ファイルを選んでください")
    If VarType(HtmlPath) = vbBoolean Then Exit Sub

    Dim Document As Object: Set Document = GetTargetDocument()

    Dim View As WordInteractiveView: Set View = New WordInteractiveView
    View.TemplatePath = GetTemplatePath()
    View.InsertHtmlFile Document, CStr(HtmlPath)
    Debug.Print "差し込みました: " & Document.Name & "(「対話型キャンバス」タブを開いてください)"
End Sub

'***************************************************************************************************
'* 機能　　：開いている文書の対話型ビューを消します
'***************************************************************************************************
Public Sub Demo_RemoveInteractiveView()
    Dim Document As Object: Set Document = GetTargetDocument()

    Dim View As WordInteractiveView: Set View = New WordInteractiveView
    Debug.Print "消した対話型ビューの数: " & View.RemoveInteractiveView(Document)
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：差し込み先の文書を返します
'---------------------------------------------------------------------------------------------------
'* 機能説明：起動中の Word のアクティブな文書。無ければ Word を起動して、新しく作ります
'***************************************************************************************************
Private Function GetTargetDocument() As Object
    Dim WordApp As Object
    On Error Resume Next
    Set WordApp = GetObject(, "Word.Application")
    On Error GoTo 0
    If WordApp Is Nothing Then Set WordApp = CreateObject("Word.Application")
    WordApp.Visible = True

    If WordApp.Documents.Count = 0 Then
        Set GetTargetDocument = WordApp.Documents.Add
        Exit Function
    End If
    Set GetTargetDocument = WordApp.ActiveDocument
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
    If VarType(Picked) = vbBoolean Then Err.Raise vbObjectError + 520, "Demo_WordInteractiveView", "雛形が選ばれませんでした"
    GetTemplatePath = Picked
End Function

'***************************************************************************************************
'* 機能　　：文書の見出し(見出し 1～3)と文字数を並べた HTML を返します
'---------------------------------------------------------------------------------------------------
'* 機能説明：・見出しの段落は、OutlineLevel(1～3)で見分けます。見出しが無ければ、その旨を出します
'            ・見出しをクリックすると、目次の中でその見出しが光るだけです(Word の本文へは移動しません)
'***************************************************************************************************
Private Function SummaryHtml(Document As Object) As String
    Dim Items As String
    Dim Count As Long
    Dim Paragraph As Object
    For Each Paragraph In Document.Paragraphs
        Dim Level As Long: Level = Paragraph.OutlineLevel
        If Level >= 1 And Level <= 3 Then
            Dim Text As String: Text = Trim$(Replace(Paragraph.Range.Text, vbCr, ""))
            If LenB(Text) > 0 Then
                Items = Items & "<li class='l" & Level & "'>" & HtmlEscape(Text) & "</li>"
                Count = Count + 1
            End If
        End If
    Next
    If Count = 0 Then Items = "<li class='none'>見出し (見出し 1～3) がありません</li>"

    Dim H As String
    H = H & "<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>" & vbLf
    H = H & "<style>" & vbLf
    H = H & "body{margin:0;background:#0f172a;color:#e2e8f0;font-family:'Yu Gothic UI','Segoe UI',sans-serif}" & vbLf
    H = H & "main{padding:32px 40px;display:grid;gap:20px}" & vbLf
    H = H & "h1{margin:0;font-size:28px}" & vbLf
    H = H & ".cards{display:flex;gap:16px;flex-wrap:wrap}" & vbLf
    H = H & ".card{background:#1e293b;border-radius:12px;padding:16px 24px;min-width:140px}" & vbLf
    H = H & ".card b{display:block;font-size:32px;color:#38bdf8}" & vbLf
    H = H & "ul{list-style:none;margin:0;padding:16px 24px;background:#1e293b;border-radius:12px}" & vbLf
    H = H & "li{padding:6px 8px;border-radius:6px;cursor:pointer}li:hover{background:#334155}" & vbLf
    H = H & "li.l2{padding-left:28px}li.l3{padding-left:48px;color:#94a3b8}li.on{background:#38bdf8;color:#0f172a}" & vbLf
    H = H & "</style></head><body><main>" & vbLf
    H = H & "<h1>" & HtmlEscape(Document.Name) & " の概要</h1>" & vbLf
    H = H & "<div class='cards'>"
    H = H & "<div class='card'>文字数<b>" & Document.ComputeStatistics(3) & "</b></div>"
    H = H & "<div class='card'>段落<b>" & Document.Paragraphs.Count & "</b></div>"
    H = H & "<div class='card'>見出し<b>" & Count & "</b></div>"
    H = H & "</div>" & vbLf
    H = H & "<ul id='toc'>" & Items & "</ul>" & vbLf
    H = H & "<p>VBA から差し込みました (" & Format$(Now, "yyyy/mm/dd hh:nn") & " 時点)</p>" & vbLf
    H = H & "</main><script>(function(){" & vbLf
    H = H & "document.getElementById('toc').addEventListener('click',function(e){" & vbLf
    H = H & "var li=e.target.closest('li');if(!li)return;" & vbLf
    H = H & "document.querySelectorAll('li.on').forEach(function(x){x.classList.remove('on')});li.classList.add('on');});" & vbLf
    H = H & "})();</script></body></html>"
    SummaryHtml = H
End Function

'***************************************************************************************************
'* 機能　　：文字列を HTML のテキストに入れられる形にします
'***************************************************************************************************
Private Function HtmlEscape(ByVal Text As String) As String
    Dim Result As String: Result = Text
    Result = Replace(Result, "&", "&amp;")
    Result = Replace(Result, "<", "&lt;")
    Result = Replace(Result, ">", "&gt;")
    Result = Replace(Result, """", "&quot;")
    Result = Replace(Result, "'", "&#39;")
    HtmlEscape = Result
End Function
