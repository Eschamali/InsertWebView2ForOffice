VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WordInteractiveView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       自作の HTML を、Word の「対話型ビュー」(対話型キャンバス) として差し込むための Class です
'                   Copilot も Office.js も CDP も使わず、VBA の標準メソッドだけで差し込みます
'***************************************************************************************************
'* 機能　　：雛形(InteractiveViewTemplate.xml)の目印を HTML などに置き換えて一時ファイルに書き出し、
'            Range.InsertFile で文書の先頭に差し込みます
'
'                このClass
'            ・TemplatePath                                  雛形のフルパス(読み書き)。Let した時点で読み込みます
'            ・HasInteractiveView(Document)                  文書に対話型ビューがあるかを返します
'            ・RemoveInteractiveView(Document)               文書の対話型ビューを消し、消した数を返します
'            ・InsertHtml(Document, HtmlText)                HTML の文字列を差し込みます(今のビューは置き換えます)
'            ・InsertHtmlFile(Document, HtmlPath)            HTML ファイル(UTF-8)を差し込みます
'            ・BuildXml(HtmlText)                            差し込む XML の文字列を作るだけ(確認用)
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim View As WordInteractiveView: Set View = New WordInteractiveView
'            View.TemplatePath = ThisWorkbook.Path & "\InteractiveViewTemplate.xml"
'            View.InsertHtmlFile WordApp.ActiveDocument, "C:\work\dashboard.html"
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・雛形は、Word の「Word XML ドキュメント」形式(Flat OPC)です。zip ではなく、ただのテキストです
'            ・対話型ビューの正体は、本文の段落に置いた 1pt 四方の浮いた図形です。中身は Excel のキャンバスと同じ
'              chartEx の <cx:dashboard> で、HTML は <cx:artifact name="index" type="html"> のテキストに入ります
'            ・図形の代替テキスト(descr)の "Microsoft.Word.InteractiveView/v1|index.html" が、対話型ビューの目印です
'            ・Word は Object(遅延バインディング)で受けます。Excel からでも Word の VBA からでも使えます
'* 注意事項：・対話型ビューは、まだ一般には公開されていない機能です。描画されるのは、Word 本体の機能フラグ
'              (InteractiveViewV1 / InteractiveViewReadApis)が入っている Word だけです。入っていない Word では描画されず、
'              本文の左上に「このビジュアルは、お使いのバージョンの Excel では利用できません」が 1 文字ずつ縦に並びます
'              (幅 1pt の図形の中に、chartEx の代わりの文字が出るため。ファイルは壊れません)
'            ・文書に持てる対話型ビューは 1 つです。InsertHtml は、今あるビューを消してから差し込みます
'            ・entrypoint と artifact の名前は index に決め打ちです。Word のキャンバスが index を読みに行くためです
'            ・CharacterCodeConversion.cls が必要です
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                            ■■■ 必要なクラス変数/定数宣言 ■■■
'***************************************************************************************************
'------ 定数 ------
'雛形の中の目印
Private Const TokenHtml          As String = "{{ArtifactHtml}}"
Private Const TokenDocPrId       As String = "{{DocPrId}}"

'対話型ビューの図形の代替テキスト(Word が付ける目印)
Private Const ViewMarker         As String = "Microsoft.Word.InteractiveView/"

'一時ファイルの名前の頭
Private Const TempFilePrefix     As String = "WordInteractiveView_"

'------ 変数 ------
Private TemplateFullPath As String
Private TemplateText     As String



'***************************************************************************************************
'                                ■■■ プロパティメソッド ■■■
'***************************************************************************************************
'* 機能　　：雛形のフルパスを指定し、中身を読み込みます
'---------------------------------------------------------------------------------------------------
'* LET引数 ：InteractiveViewTemplate.xml のフルパス
'---------------------------------------------------------------------------------------------------
'* 注意事項：・目印が 1 つでも欠けていたら、エラーにします
'***************************************************************************************************
Public Property Let TemplatePath(FullPath As String)
    Dim Text As String: Text = ReadUtf8File(FullPath)

    Dim Token As Variant
    For Each Token In Array(TokenHtml, TokenDocPrId)
        If InStr(1, Text, Token, vbBinaryCompare) = 0 Then
            Err.Raise vbObjectError + 513, "WordInteractiveView.TemplatePath", "雛形に目印 " & Token & " がありません: " & FullPath
        End If
    Next

    TemplateFullPath = FullPath
    TemplateText = Text
End Property

Public Property Get TemplatePath() As String
    TemplatePath = TemplateFullPath
End Property



'***************************************************************************************************
'                                ■■■ パブリックメソッド ■■■
'***************************************************************************************************
'* 機能　　：文書に対話型ビューがあるかを返します
'---------------------------------------------------------------------------------------------------
'* 返り値　：True で、ある
'* 引数　　：TargetDocument 調べる文書(Word.Document)
'---------------------------------------------------------------------------------------------------
'* 機能説明：・本文の浮いた図形(Shapes)のうち、代替テキストが Microsoft.Word.InteractiveView/ で始まるものを探します
'***************************************************************************************************
Public Function HasInteractiveView(TargetDocument As Object) As Boolean
    HasInteractiveView = (CountViewShapes(TargetDocument, False) > 0)
End Function

'***************************************************************************************************
'* 機能　　：文書の対話型ビューを消します
'---------------------------------------------------------------------------------------------------
'* 返り値　：消した図形の数
'* 引数　　：TargetDocument 対象の文書(Word.Document)
'***************************************************************************************************
Public Function RemoveInteractiveView(TargetDocument As Object) As Long
    RemoveInteractiveView = CountViewShapes(TargetDocument, True)
End Function

'***************************************************************************************************
'* 機能　　：HTML の文字列を、対話型ビューとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 引数　　：TargetDocument 差し込み先の文書(Word.Document)
'            HtmlText       HTML(<!DOCTYPE html> から </html> まで)
'---------------------------------------------------------------------------------------------------
'* 機能説明：・今ある対話型ビューを消してから、文書の先頭に差し込みます(文書に持てるのは 1 つのため)
'            ・本文の文字は変えません。図形は先頭の段落にくっつきます
'* 注意事項：・一時ファイルは %TEMP% に書き、差し込んだら消します
'            ・差し込んだ後に「対話型キャンバス」のタブを開くと、HTML が描画されます
'***************************************************************************************************
Public Sub InsertHtml(TargetDocument As Object, ByVal HtmlText As String)
    If TargetDocument Is Nothing Then
        Err.Raise vbObjectError + 516, "WordInteractiveView.InsertHtml", "差し込み先の文書がありません"
    End If

    '一時ファイルに書き出す(先に作っておけば、ここで失敗しても文書は変わりません)
    Dim Xml As String: Xml = BuildXml(HtmlText)
    Dim TempFolder As String: TempFolder = Environ$("TEMP")
    Dim TempName As String: TempName = TempFilePrefix & Format$(Now, "yyyymmddhhnnss") & "_" & Format$(Int(Rnd * 100000000), "00000000") & ".xml"
    WriteUtf8File TempFolder, TempName, Xml

    '差し込む(失敗しても一時ファイルは消す)
    On Error GoTo Cleanup
    RemoveInteractiveView TargetDocument

    '元の先頭の段落の書式を覚えておきます(下で段落をつなぐと、雛形の段落の書式「標準」になってしまうため)
    Dim ParagraphCount As Long: ParagraphCount = TargetDocument.Paragraphs.Count
    Dim FirstStyleName As String: FirstStyleName = TargetDocument.Paragraphs(1).Style
    Dim FirstFormat As Object: Set FirstFormat = TargetDocument.Paragraphs(1).Format.Duplicate

    TargetDocument.Range(0, 0).InsertFile TempFolder & "\" & TempName

    'InsertFile は、雛形の段落を段落記号ごと入れるので、先頭に空の段落が 1 つ増えます。
    'その段落記号を消して、図形を元の先頭の段落にくっつけ、書式を戻します
    '(Characters.Last.Delete では、図形まで消えました。段落記号の 1 文字だけを Range で指して消します)
    If TargetDocument.Paragraphs.Count = ParagraphCount + 1 Then
        Dim FirstEnd As Long: FirstEnd = TargetDocument.Paragraphs(1).Range.End
        TargetDocument.Range(FirstEnd - 1, FirstEnd).Delete
        TargetDocument.Paragraphs(1).Style = FirstStyleName
        TargetDocument.Paragraphs(1).Format = FirstFormat
    End If

Cleanup:
    Dim ErrNumber As Long: ErrNumber = Err.Number
    Dim ErrDescription As String: ErrDescription = Err.Description
    On Error Resume Next
    Kill TempFolder & "\" & TempName
    On Error GoTo 0
    If ErrNumber <> 0 Then Err.Raise ErrNumber, "WordInteractiveView.InsertHtml", ErrDescription
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を、対話型ビューとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 引数　　：HtmlFullPath HTML ファイルのフルパス。ほかは InsertHtml と同じ
'***************************************************************************************************
Public Sub InsertHtmlFile(TargetDocument As Object, HtmlFullPath As String)
    InsertHtml TargetDocument, ReadUtf8File(HtmlFullPath)
End Sub

'***************************************************************************************************
'* 機能　　：差し込む XML(Flat OPC)の文字列を作ります
'---------------------------------------------------------------------------------------------------
'* 返り値　：XML の文字列
'* 引数　　：HtmlText HTML
'---------------------------------------------------------------------------------------------------
'* 機能説明：・確認用です。UTF-8 で保存すれば、Word でそのまま開けます(対話型ビューを 1 つ持つ、本文が空の文書になります)
'***************************************************************************************************
Public Function BuildXml(ByVal HtmlText As String) As String
    If LenB(TemplateText) = 0 Then
        Err.Raise vbObjectError + 514, "WordInteractiveView.BuildXml", "先に TemplatePath を指定してください"
    End If

    Dim Xml As String: Xml = TemplateText
    Xml = Replace(Xml, TokenHtml, XmlEscape(StripBom(HtmlText)), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenDocPrId, CStr(NewDocPrId()), , , vbBinaryCompare)
    BuildXml = Xml
End Function



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：対話型ビューの図形を数えます(消すこともできます)
'---------------------------------------------------------------------------------------------------
'* 返り値　：見つけた(消した)図形の数
'* 引数　　：TargetDocument 対象の文書
'            DeleteFound    True で、見つけた図形を消す
'***************************************************************************************************
Private Function CountViewShapes(TargetDocument As Object, DeleteFound As Boolean) As Long
    Dim Found As Long
    Dim i As Long
    '消すと番号がずれるので、後ろから見ます
    For i = TargetDocument.Shapes.Count To 1 Step -1
        If IsViewShape(TargetDocument.Shapes(i)) Then
            Found = Found + 1
            If DeleteFound Then TargetDocument.Shapes(i).Delete
        End If
    Next
    CountViewShapes = Found
End Function

'***************************************************************************************************
'* 機能　　：図形が対話型ビューかを返します(代替テキストで見分けます)
'***************************************************************************************************
Private Function IsViewShape(Shape As Object) As Boolean
    Dim AltText As String
    On Error Resume Next
    AltText = Shape.AlternativeText
    On Error GoTo 0
    IsViewShape = (Left$(AltText, Len(ViewMarker)) = ViewMarker)
End Function

'***************************************************************************************************
'* 機能　　：図形の番号(docPr の id)を作ります
'---------------------------------------------------------------------------------------------------
'* 機能説明：・文書の中で重ならなければよい番号です。Word が手本で付けた値と同じく、大きな数にします
'***************************************************************************************************
Private Function NewDocPrId() As Long
    Static Seeded As Boolean
    If Not Seeded Then Randomize: Seeded = True
    NewDocPrId = 100000000 + Int(Rnd * 1900000000)
End Function

'***************************************************************************************************
'* 機能　　：文字列を XML のテキストに入れられる形にします
'***************************************************************************************************
Private Function XmlEscape(ByVal Text As String) As String
    Dim Result As String: Result = Text
    Result = Replace(Result, "&", "&amp;")
    Result = Replace(Result, "<", "&lt;")
    Result = Replace(Result, ">", "&gt;")
    Result = Replace(Result, """", "&quot;")
    Result = Replace(Result, vbCr, "&#xD;")
    XmlEscape = Result
End Function

'***************************************************************************************************
'* 機能　　：先頭の BOM(U+FEFF)を外します
'***************************************************************************************************
Private Function StripBom(ByVal Text As String) As String
    If Left$(Text, 1) = ChrW$(&HFEFF) Then
        StripBom = Mid$(Text, 2)
    Else
        StripBom = Text
    End If
End Function

'***************************************************************************************************
'* 機能　　：UTF-8 のファイルを読み込みます
'***************************************************************************************************
Private Function ReadUtf8File(ByVal FullPath As String) As String
    If LenB(Dir$(FullPath)) = 0 Then
        Err.Raise vbObjectError + 515, "WordInteractiveView", "ファイルがありません: " & FullPath
    End If

    Dim Position As Long: Position = InStrRev(FullPath, "\")
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Dim Bytes() As Byte: Bytes = Converter.BytesFromSavedFile(Left$(FullPath, Position - 1), Mid$(FullPath, Position + 1))
    ReadUtf8File = StripBom(Converter.BytesToString(Bytes))
End Function

'***************************************************************************************************
'* 機能　　：文字列を UTF-8(BOM なし)のファイルに書き出します
'***************************************************************************************************
Private Sub WriteUtf8File(ByVal FolderPath As String, ByVal FileName As String, ByVal Text As String)
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Dim Bytes() As Byte: Bytes = Converter.BytesFromString(Text)
    Converter.BytesToSaveFile Bytes, FolderPath, FileName
End Sub
