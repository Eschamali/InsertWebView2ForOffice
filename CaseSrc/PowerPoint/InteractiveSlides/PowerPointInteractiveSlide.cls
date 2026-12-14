VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PowerPointInteractiveSlide"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       自作の HTML を、PowerPoint の「対話型スライド」として差し込むための Class です
'                   Office.js も CDP も使わず、VBA の標準メソッドだけで差し込みます
'***************************************************************************************************
'* 機能　　：雛形(InteractiveSlideTemplate.xml)の目印を HTML などに置き換えて一時ファイルに書き出し、
'            Slides.InsertFromFile で差し込みます
'
'                このClass
'            ・TemplatePath                                  雛形のフルパス(読み書き)。Let した時点で読み込みます
'            ・FitToSlide                                    html と body をスライドいっぱいの大きさにする CSS を足すか(読み書き、既定 True)
'            ・ImagePath                                     サムネイル兼、印刷などで出す画像(PNG / JPEG)のフルパス(読み書き)。空なら雛形の画像
'            ・InsertHtml(Presentation, HtmlText, ...)       HTML の文字列を差し込み、入ったスライドを返します
'            ・InsertHtmlFile(Presentation, HtmlPath, ...)   HTML ファイル(UTF-8)を差し込み、入ったスライドを返します
'            ・BuildXml(HtmlText, ...)                       差し込む XML の文字列を作るだけ(確認用)
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim Slide As Object
'            Dim Builder As PowerPointInteractiveSlide: Set Builder = New PowerPointInteractiveSlide
'            Builder.TemplatePath = ThisWorkbook.Path & "\InteractiveSlideTemplate.xml"
'            Set Slide = Builder.InsertHtmlFile(PptApp.ActivePresentation, "C:\work\chart.html", "売上の推移")
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・雛形は、PowerPoint の「PowerPoint XML プレゼンテーション」形式(Flat OPC)です。zip ではなく、ただのテキストです
'            ・スライドの中身は、組み込みのアドイン「Copilot Content Block」(fa000000210)の ContentApp です。
'              HTML はその設定値 contentBlockHtml に入り、スライドを表示すると web-previewer で描画されます
'            ・設定値は JSON の値として保存されるので、HTML は「JSON の文字列にする → XML の属性値にする」の 2 段階で置き換えます
'            ・PowerPoint は Object(遅延バインディング)で受けます。Excel からでも PowerPoint の VBA からでも使えます
'* 注意事項：・描画されるのは、Copilot Content Block を持っている PowerPoint for Microsoft 365 だけのはずです(Windows 版でのみ確認)
'            ・左のサムネイル一覧と、印刷、PDF、スマートフォンなどでは、HTML の代わりに画像が出ます。
'              ImagePath を指定しなければ、雛形の画像(「対話型スライド」と書いた画像)です
'            ・タイトルは、Copilot のスライドと同じく、スライドの上の外側に置きます(見えませんが、一覧や読み上げに使われます)
'            ・web-previewer は html と body の幅を「中身に合わせる」(min-content → fit-content)にします。中身が position:absolute だけの
'              HTML などは幅が 0 になり、何も見えません。FitToSlide が True(既定)なら、それを打ち消す CSS を足します
'            ・CharacterCodeConversion.cls が必要です
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                               ■■■ 必要なAPI宣言 ■■■
'***************************************************************************************************
'バイト配列を Base64 の文字列にします
Private Declare PtrSafe Function CryptBinaryToString Lib "Crypt32" Alias "CryptBinaryToStringW" ( _
    ByRef pbBinary As Byte, _
    ByVal cbBinary As Long, _
    ByVal dwFlags As Long, _
    ByVal pszString As LongPtr, _
    ByRef pcchString As Long _
    ) As Long



'***************************************************************************************************
'                            ■■■ 必要なクラス変数/定数宣言 ■■■
'***************************************************************************************************
'------ 定数 ------
'雛形の中の目印
Private Const TokenHtml          As String = "{{ContentBlockHtml}}"
Private Const TokenInitialState  As String = "{{ContentBlockInitialState}}"
Private Const TokenWebExtId      As String = "{{WebExtensionId}}"
Private Const TokenSlideTitle    As String = "{{SlideTitle}}"
Private Const TokenAltText       As String = "{{AltText}}"

'一時ファイルの名前の頭
Private Const TempFilePrefix     As String = "PptInteractiveSlide_"

'雛形の中の画像(サムネイル兼 Fallback)の部品と、それを指す rels
Private Const ImagePartPng       As String = "pkg:name=""/ppt/media/image1.png"" pkg:contentType=""image/png"""
Private Const ImagePartJpeg      As String = "pkg:name=""/ppt/media/image1.jpeg"" pkg:contentType=""image/jpeg"""
Private Const ImageTargetPng     As String = "Target=""../media/image1.png"""
Private Const ImageTargetJpeg    As String = "Target=""../media/image1.jpeg"""
Private Const BinaryDataStart    As String = "<pkg:binaryData>"
Private Const BinaryDataEnd      As String = "</pkg:binaryData>"

'CryptBinaryToString の形式(Base64、76 文字ではなく 64 文字ごとに CRLF)
Private Const CRYPT_STRING_BASE64 As Long = &H1

'FitToSlide で足す CSS(web-previewer が html に付ける width:fit-content などを打ち消します)
Private Const FitToSlideStyle    As String = "<style data-ppt-interactive-slide=""fit"">html,body{width:100vw!important;height:100vh!important}</style>"

'------ 変数 ------
Private TemplateFullPath As String
Private TemplateText     As String
Private UseFitToSlide    As Boolean
Private ImageFullPath    As String
Private ImageBase64      As String
Private ImageIsJpeg      As Boolean



'***************************************************************************************************
'                                ■■■ プロパティメソッド ■■■
'***************************************************************************************************
'* 機能　　：雛形のフルパスを指定し、中身を読み込みます
'---------------------------------------------------------------------------------------------------
'* LET引数 ：InteractiveSlideTemplate.xml のフルパス
'---------------------------------------------------------------------------------------------------
'* 注意事項：・目印が 1 つでも欠けていたら、エラーにします
'***************************************************************************************************
Public Property Let TemplatePath(FullPath As String)
    Dim Text As String: Text = ReadUtf8File(FullPath)

    Dim Token As Variant
    For Each Token In Array(TokenHtml, TokenInitialState, TokenWebExtId, TokenSlideTitle, TokenAltText)
        If InStr(1, Text, Token, vbBinaryCompare) = 0 Then
            Err.Raise vbObjectError + 513, "PowerPointInteractiveSlide.TemplatePath", "雛形に目印 " & Token & " がありません: " & FullPath
        End If
    Next

    TemplateFullPath = FullPath
    TemplateText = Text
End Property

Public Property Get TemplatePath() As String
    TemplatePath = TemplateFullPath
End Property

'***************************************************************************************************
'* 機能　　：html と body をスライドいっぱい(100vw × 100vh)の大きさにする CSS を足すかを指定します
'---------------------------------------------------------------------------------------------------
'* LET引数 ：True で足す(既定)、False で HTML をそのまま入れる
'---------------------------------------------------------------------------------------------------
'* 機能説明：・web-previewer は、html に width:min-content → fit-content を当て、body も fit-content にします。
'              中身の幅が決まらない HTML(position:absolute の要素だけ、canvas を親の幅に合わせる、など)は、幅が 0 になり何も見えません
'            ・True のときは、</head> の前(無ければ先頭)に <style> を 1 つ足して、html と body を 100vw × 100vh にします
'* 注意事項：・スライドより大きな中身を、previewer に合わせて縮めて見せたい HTML では、False にしてください
'***************************************************************************************************
Public Property Let FitToSlide(Value As Boolean)
    UseFitToSlide = Value
End Property

Public Property Get FitToSlide() As Boolean
    FitToSlide = UseFitToSlide
End Property

'***************************************************************************************************
'* 機能　　：サムネイル兼、印刷などで HTML の代わりに出す画像を指定します
'---------------------------------------------------------------------------------------------------
'* LET引数 ：PNG か JPEG のフルパス。空の文字列で、雛形の画像に戻します
'---------------------------------------------------------------------------------------------------
'* 機能説明：・左のサムネイル一覧、印刷、PDF、スマートフォン、対話型スライドに対応していない PowerPoint で出る画像です
'              (webextension の snapshot と、mc:Fallback の画像が、同じ 1 枚を指しています)
'            ・Let した時点で読み込み、PNG か JPEG かを中身(先頭のバイト)で見分けます
'* 注意事項：・スライドいっぱい(16:9)に引き伸ばして表示されます。16:9 の画像(1280×720 など)を使ってください
'            ・PNG / JPEG 以外はエラーにします
'***************************************************************************************************
Public Property Let ImagePath(FullPath As String)
    If LenB(FullPath) = 0 Then
        ImageFullPath = vbNullString
        ImageBase64 = vbNullString
        ImageIsJpeg = False
        Exit Property
    End If

    If LenB(Dir$(FullPath)) = 0 Then
        Err.Raise vbObjectError + 517, "PowerPointInteractiveSlide.ImagePath", "画像がありません: " & FullPath
    End If
    If FileLen(FullPath) < 4 Then
        Err.Raise vbObjectError + 518, "PowerPointInteractiveSlide.ImagePath", "画像が空です: " & FullPath
    End If

    Dim Position As Long: Position = InStrRev(FullPath, "\")
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Dim Bytes() As Byte: Bytes = Converter.BytesFromSavedFile(Left$(FullPath, Position - 1), Mid$(FullPath, Position + 1))

    '先頭のバイトで PNG か JPEG かを見分けます
    Dim Head As Long: Head = LBound(Bytes)
    Dim IsPng As Boolean
    IsPng = (Bytes(Head) = &H89 And Bytes(Head + 1) = &H50 And Bytes(Head + 2) = &H4E And Bytes(Head + 3) = &H47)
    Dim IsJpeg As Boolean
    IsJpeg = (Bytes(Head) = &HFF And Bytes(Head + 1) = &HD8 And Bytes(Head + 2) = &HFF)
    If Not (IsPng Or IsJpeg) Then
        Err.Raise vbObjectError + 519, "PowerPointInteractiveSlide.ImagePath", "PNG か JPEG の画像を指定してください: " & FullPath
    End If

    ImageBase64 = ToBase64(Bytes)
    ImageIsJpeg = IsJpeg
    ImageFullPath = FullPath
End Property

Public Property Get ImagePath() As String
    ImagePath = ImageFullPath
End Property



'***************************************************************************************************
'                                ■■■ パブリックメソッド ■■■
'***************************************************************************************************
'* 機能　　：HTML の文字列を、対話型スライドとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだスライド(PowerPoint.Slide)
'* 引数　　：TargetPresentation 差し込み先のプレゼンテーション(PowerPoint.Presentation)
'            HtmlText           HTML(<!DOCTYPE html> から </html> まで)
'            SlideTitle         スライドのタイトル(スライドの外に置くので見えません)
'            AltText            代替テキスト。省略すると SlideTitle と同じにします
'            InitialState       開いたときの状態(contentBlockInitialState)。JSON の文字列で渡します
'            InsertAfter        このスライド番号の後ろに差し込みます。0 で先頭、省略(-1)で最後
'---------------------------------------------------------------------------------------------------
'* 注意事項：・一時ファイルは %TEMP% に書き、差し込んだら消します
'***************************************************************************************************
Public Function InsertHtml(TargetPresentation As Object, ByVal HtmlText As String, Optional SlideTitle As String = "対話型スライド", _
                           Optional AltText As String = vbNullString, Optional InitialState As String = "{}", _
                           Optional InsertAfter As Long = -1) As Object
    If TargetPresentation Is Nothing Then
        Err.Raise vbObjectError + 516, "PowerPointInteractiveSlide.InsertHtml", "差し込み先のプレゼンテーションがありません"
    End If

    '差し込む位置を決める
    Dim AfterIndex As Long: AfterIndex = InsertAfter
    If AfterIndex < 0 Or AfterIndex > TargetPresentation.Slides.Count Then AfterIndex = TargetPresentation.Slides.Count

    '一時ファイルに書き出す
    Dim TempFolder As String: TempFolder = Environ$("TEMP")
    Dim TempName As String: TempName = TempFilePrefix & Format$(Now, "yyyymmddhhnnss") & "_" & Mid$(NewGuidText(), 2, 8) & ".xml"
    WriteUtf8File TempFolder, TempName, BuildXml(HtmlText, SlideTitle, AltText, InitialState)

    '差し込む(失敗しても一時ファイルは消す)
    On Error GoTo Cleanup
    TargetPresentation.Slides.InsertFromFile TempFolder & "\" & TempName, AfterIndex, 1, 1
    Set InsertHtml = TargetPresentation.Slides(AfterIndex + 1)

Cleanup:
    Dim ErrNumber As Long: ErrNumber = Err.Number
    Dim ErrDescription As String: ErrDescription = Err.Description
    On Error Resume Next
    Kill TempFolder & "\" & TempName
    On Error GoTo 0
    If ErrNumber <> 0 Then Err.Raise ErrNumber, "PowerPointInteractiveSlide.InsertHtml", ErrDescription
End Function

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を、対話型スライドとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだスライド(PowerPoint.Slide)
'* 引数　　：HtmlFullPath HTML ファイルのフルパス。ほかは InsertHtml と同じ
'***************************************************************************************************
Public Function InsertHtmlFile(TargetPresentation As Object, HtmlFullPath As String, Optional SlideTitle As String = "対話型スライド", _
                               Optional AltText As String = vbNullString, Optional InitialState As String = "{}", _
                               Optional InsertAfter As Long = -1) As Object
    Set InsertHtmlFile = InsertHtml(TargetPresentation, ReadUtf8File(HtmlFullPath), SlideTitle, AltText, InitialState, InsertAfter)
End Function

'***************************************************************************************************
'* 機能　　：差し込む XML(Flat OPC)の文字列を作ります
'---------------------------------------------------------------------------------------------------
'* 返り値　：XML の文字列
'* 引数　　：InsertHtml と同じ
'---------------------------------------------------------------------------------------------------
'* 機能説明：・確認用です。WriteUtf8File と同じように UTF-8 で保存すれば、PowerPoint でそのまま開けます
'***************************************************************************************************
Public Function BuildXml(ByVal HtmlText As String, Optional SlideTitle As String = "対話型スライド", _
                         Optional AltText As String = vbNullString, Optional InitialState As String = "{}") As String
    If LenB(TemplateText) = 0 Then
        Err.Raise vbObjectError + 514, "PowerPointInteractiveSlide.BuildXml", "先に TemplatePath を指定してください"
    End If

    Dim UseAltText As String: UseAltText = AltText
    If LenB(UseAltText) = 0 Then UseAltText = SlideTitle

    Dim Html As String: Html = StripBom(HtmlText)
    If UseFitToSlide Then Html = AddFitToSlideStyle(Html)

    Dim Xml As String: Xml = TemplateText
    If LenB(ImageBase64) > 0 Then Xml = ReplaceImage(Xml)
    Xml = Replace(Xml, TokenHtml, XmlEscape(ToJsonString(Html)), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenInitialState, XmlEscape(ToJsonString(InitialState)), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenWebExtId, NewGuidText(), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenSlideTitle, XmlEscape(SlideTitle), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenAltText, XmlEscape(UseAltText), , , vbBinaryCompare)
    BuildXml = Xml
End Function



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：文字列を JSON の文字列リテラル("..." の形)にします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・\ と " と制御文字をエスケープします。改行などは \n の形になるので、結果に生の改行は残りません
'***************************************************************************************************
Private Function ToJsonString(ByVal Text As String) As String
    Dim Result As String: Result = Text
    Result = Replace(Result, "\", "\\")
    Result = Replace(Result, """", "\""")
    Result = Replace(Result, vbCr, "\r")
    Result = Replace(Result, vbLf, "\n")
    Result = Replace(Result, vbTab, "\t")

    '残りの制御文字(0x00～0x1F)は \u00XX にします
    Dim Code As Long
    For Code = 0 To 31
        If InStr(1, Result, ChrW$(Code), vbBinaryCompare) > 0 Then
            Result = Replace(Result, ChrW$(Code), "\u00" & Right$("0" & Hex$(Code), 2))
        End If
    Next

    ToJsonString = """" & Result & """"
End Function

'***************************************************************************************************
'* 機能　　：雛形の画像を、ImagePath の画像に置き換えます
'---------------------------------------------------------------------------------------------------
'* 機能説明：・<pkg:binaryData> の中の Base64 を入れ替えます。JPEG のときは、部品名・Content-Type・rels の Target も .jpeg にします
'***************************************************************************************************
Private Function ReplaceImage(ByVal Xml As String) As String
    Dim PartPosition As Long: PartPosition = InStr(1, Xml, ImagePartPng, vbBinaryCompare)
    If PartPosition = 0 Then
        Err.Raise vbObjectError + 521, "PowerPointInteractiveSlide.ReplaceImage", "雛形に画像の部品(/ppt/media/image1.png)がありません"
    End If

    Dim DataStart As Long: DataStart = InStr(PartPosition, Xml, BinaryDataStart, vbBinaryCompare)
    Dim DataEnd As Long: DataEnd = InStr(DataStart + 1, Xml, BinaryDataEnd, vbBinaryCompare)
    If DataStart = 0 Or DataEnd = 0 Then
        Err.Raise vbObjectError + 522, "PowerPointInteractiveSlide.ReplaceImage", "雛形の画像の部品に <pkg:binaryData> がありません"
    End If

    Dim Result As String
    Result = Left$(Xml, DataStart - 1 + Len(BinaryDataStart)) & ImageBase64 & Mid$(Xml, DataEnd)

    If ImageIsJpeg Then
        Result = Replace(Result, ImagePartPng, ImagePartJpeg, , , vbBinaryCompare)
        Result = Replace(Result, ImageTargetPng, ImageTargetJpeg, , , vbBinaryCompare)
    End If
    ReplaceImage = Result
End Function

'***************************************************************************************************
'* 機能　　：バイト配列を Base64 の文字列(64 文字ごとに CRLF)にします
'***************************************************************************************************
Private Function ToBase64(Bytes() As Byte) As String
    Dim Size As Long: Size = UBound(Bytes) - LBound(Bytes) + 1
    Dim Length As Long

    '1 回目で長さ(終端の null を含む)を受け取り、2 回目で書き込みます
    If CryptBinaryToString(Bytes(LBound(Bytes)), Size, CRYPT_STRING_BASE64, 0, Length) = 0 Then
        Err.Raise vbObjectError + 523, "PowerPointInteractiveSlide.ToBase64", "Base64 の長さを求められませんでした: " & Err.LastDllError
    End If

    Dim Text As String: Text = String$(Length, vbNullChar)
    If CryptBinaryToString(Bytes(LBound(Bytes)), Size, CRYPT_STRING_BASE64, StrPtr(Text), Length) = 0 Then
        Err.Raise vbObjectError + 524, "PowerPointInteractiveSlide.ToBase64", "Base64 にできませんでした: " & Err.LastDllError
    End If

    '2 回目の後の Length は、終端の null を含まない文字数です
    ToBase64 = Left$(Text, Length)
End Function

'***************************************************************************************************
'* 機能　　：HTML に FitToSlideStyle を足します
'---------------------------------------------------------------------------------------------------
'* 機能説明：・</head> の前に足します。</head> が無ければ <body の前、それも無ければ先頭に足します
'***************************************************************************************************
Private Function AddFitToSlideStyle(ByVal Html As String) As String
    Dim Position As Long
    Position = InStr(1, Html, "</head>", vbTextCompare)
    If Position = 0 Then Position = InStr(1, Html, "<body", vbTextCompare)

    If Position = 0 Then
        AddFitToSlideStyle = FitToSlideStyle & Html
    Else
        AddFitToSlideStyle = Left$(Html, Position - 1) & FitToSlideStyle & Mid$(Html, Position)
    End If
End Function

'***************************************************************************************************
'* 機能　　：文字列を XML の属性値・テキストに入れられる形にします
'***************************************************************************************************
Private Function XmlEscape(ByVal Text As String) As String
    Dim Result As String: Result = Text
    Result = Replace(Result, "&", "&amp;")
    Result = Replace(Result, "<", "&lt;")
    Result = Replace(Result, ">", "&gt;")
    Result = Replace(Result, """", "&quot;")
    Result = Replace(Result, vbCr, "&#xD;")
    Result = Replace(Result, vbLf, "&#xA;")
    Result = Replace(Result, vbTab, "&#x9;")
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
'* 機能　　：{XXXXXXXX-XXXX-4XXX-YXXX-XXXXXXXXXXXX} の形の ID を作ります
'---------------------------------------------------------------------------------------------------
'* 機能説明：・webextension の id に使います。同じプレゼンに何枚入れても重ならないように、毎回作ります
'***************************************************************************************************
Private Function NewGuidText() As String
    Static Seeded As Boolean
    If Not Seeded Then Randomize: Seeded = True

    Dim Hexes As String
    Dim i As Long
    For i = 1 To 32
        Select Case i
            Case 13: Hexes = Hexes & "4"
            Case 17: Hexes = Hexes & Hex$(8 + Int(Rnd * 4))
            Case Else: Hexes = Hexes & Hex$(Int(Rnd * 16))
        End Select
    Next

    NewGuidText = "{" & Mid$(Hexes, 1, 8) & "-" & Mid$(Hexes, 9, 4) & "-" & Mid$(Hexes, 13, 4) & "-" & _
                  Mid$(Hexes, 17, 4) & "-" & Mid$(Hexes, 21, 12) & "}"
End Function

'***************************************************************************************************
'* 機能　　：UTF-8 のファイルを読み込みます
'***************************************************************************************************
Private Function ReadUtf8File(ByVal FullPath As String) As String
    If LenB(Dir$(FullPath)) = 0 Then
        Err.Raise vbObjectError + 515, "PowerPointInteractiveSlide", "ファイルがありません: " & FullPath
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



'***************************************************************************************************
'                           ■■■ クラス構築時プロシージャ ■■■
'***************************************************************************************************
Private Sub Class_Initialize()
    UseFitToSlide = True
End Sub
