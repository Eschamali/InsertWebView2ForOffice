VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExcelWebView2Shape"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       自作の HTML を、Excel のシートの上に「HTML の図形」(WebView2 で描くアドインの図形)として差し込むための Class です
'                   Office.js も CDP も使わず、VBA の標準メソッドだけで差し込みます
'***************************************************************************************************
'* 機能　　：PowerPoint の対話型スライドと同じ部品(Copilot の Content Block アドイン)を、Excel のシートに置きます。
'            雛形(WebView2ShapeTemplate.xml)の目印を HTML などに置き換え、xlsx(無圧縮の zip)に組んで一時ファイルに書き出し、
'            Sheets.Add の Type 引数(雛形のブック)に渡して、図形の載ったシートごと差し込みます
'
'                このClass
'            ・TemplatePath                                       雛形のフルパス(読み書き)。Let した時点で読み込みます
'            ・FitToShape                                         html と body を図形いっぱいの大きさにする CSS を足すか(読み書き。既定は True)
'            ・ImagePath                                          読み込み中や、対応していない Excel で出す画像(読み書き。省略時は薄い灰色)
'            ・InitialState                                       開いたときの状態(contentBlockInitialState)。JSON の文字列(読み書き。既定は {})
'            ・InsertHtml(TargetCell, HtmlText, ...)              HTML の文字列を、TargetCell の位置に図形として差し込みます(クリップボードを使います)
'            ・InsertHtmlFile(TargetCell, HtmlPath, ...)          HTML ファイル(UTF-8)を、TargetCell の位置に図形として差し込みます
'            ・InsertHtmlAsSheet(Workbook, HtmlText, ...)         HTML の図形が 1 つ載った新しいシートとして差し込みます(クリップボードを使いません)
'            ・InsertHtmlFileAsSheet(Workbook, HtmlPath, ...)     ↑の HTML ファイル版
'            ・SaveAsXlsx(HtmlText, SavePath, ...)                HTML の図形が 1 つ載ったブック(xlsx)を書き出すだけ(確認用)
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim Builder As ExcelWebView2Shape: Set Builder = New ExcelWebView2Shape
'            Builder.TemplatePath = ThisWorkbook.Path & "\WebView2ShapeTemplate.xml"
'            Builder.InsertHtmlFile ActiveSheet.Range("B2"), "C:\work\clock.html", 480, 320
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・図形の正体は、Bing マップなどと同じ「コンテンツ アドイン」です。アドインは PowerPoint の対話型スライドと同じ
'              Copilot の Content Block(fa000000210)を借り、その設定値(contentBlockHtml)に HTML を入れています
'            ・Excel は、PowerPoint の Flat OPC(テキストの XML 1 つ)を読めません。なので雛形は Flat OPC と同じ形で持っておき、
'              差し込むときに部品へ分けて、無圧縮の zip(xlsx)に組み直します。zip は CRC32 を計算して並べるだけなので、API は使いません
'            ・Sheets.Add の Type 引数に xlsx を渡すと、そのブックのシートが(図形も含めて)まるごと入ります。
'              InsertHtml は、この「梱包用のシート」から図形をコピーして TargetCell のシートに貼り付け、梱包用のシートを消します
'* 注意事項：・描画されるのは、Content Block が使える Excel for Microsoft 365 だけのはずです(Windows 版でのみ確認。2026/12/14 時点)
'            ・HTML からセルは読めず、書けません(Office.js もデータ連携も使えません)。見せるだけの図形です
'            ・HTML は外のサイトから読み込まれるわけではなく、ブックの中に入ります。ただし、描画は Microsoft のサーバー
'              (fa000000210.resources.office.net)のページの中で行われるので、Content Block が読み込めないとき(オフライン等)は描画されません
'            ・InsertHtml は、図形の移し替えにクリップボードを使います。それまでクリップボードに入っていたものは消えます。
'              避けたいときは、InsertHtmlAsSheet を使ってください
'            ・InsertHtml は、差し込む間だけ対象のブックとシートをアクティブにします(終わったら、元に戻します)
'            ・CharacterCodeConversion.cls が必要です
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                            ■■■ 必要なクラス変数/定数宣言 ■■■
'***************************************************************************************************
'------ 定数 ------
'雛形の中の目印
Private Const TokenHtml          As String = "{{ContentBlockHtml}}"
Private Const TokenInitialState  As String = "{{ContentBlockInitialState}}"
Private Const TokenWebExtId      As String = "{{WebExtensionId}}"
Private Const TokenSheetName     As String = "{{SheetName}}"
Private Const TokenShapeName     As String = "{{ShapeName}}"
Private Const TokenAltText       As String = "{{AltText}}"

'一時ファイル・梱包用のシートの名前の頭
Private Const TempFilePrefix     As String = "ExcelWebView2Shape_"
Private Const PackSheetPrefix    As String = "WV2梱包_"

'既定の名前
Private Const DefaultSheetName   As String = "HTML図形"
Private Const DefaultShapeName   As String = "HTML 図形"

'FitToShape で足す CSS(web-previewer が html に付ける width:fit-content などを打ち消します)
Private Const FitToShapeStyle    As String = "<style data-excel-webview2-shape=""fit"">html,body{width:100vw!important;height:100vh!important}</style>"

'雛形の中の画像(読み込み中・Fallback の画像)の部品と、それを指す rels
Private Const ImagePartPng       As String = "pkg:name=""/xl/media/image1.png"" pkg:contentType=""image/png"""
Private Const ImagePartJpeg      As String = "pkg:name=""/xl/media/image1.jpeg"" pkg:contentType=""image/jpeg"""
Private Const ImageTargetPng     As String = "Target=""../media/image1.png"""
Private Const ImageTargetJpeg    As String = "Target=""../media/image1.jpeg"""
Private Const ImagePartPathPng   As String = "/xl/media/image1.png"
Private Const ImagePartPathJpeg  As String = "/xl/media/image1.jpeg"

'雛形(Flat OPC と同じ形)を部品に分けるための目印
Private Const PartStart          As String = "<pkg:part "
Private Const PartEnd            As String = "</pkg:part>"
Private Const PartNameAttr       As String = "pkg:name="""
Private Const PartTypeAttr       As String = "pkg:contentType="""
Private Const XmlDataStart       As String = "<pkg:xmlData>"
Private Const XmlDataEnd         As String = "</pkg:xmlData>"
Private Const BinaryDataStart    As String = "<pkg:binaryData>"
Private Const BinaryDataEnd      As String = "</pkg:binaryData>"

'部品の先頭に付ける XML 宣言
Private Const XmlDeclaration     As String = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & vbCrLf

'[Content_Types].xml で Default にする種類
Private Const RelsContentType    As String = "application/vnd.openxmlformats-package.relationships+xml"
Private Const XmlContentType     As String = "application/xml"

'zip の見出しの署名
Private Const LocalHeaderSign    As Long = &H4034B50
Private Const CentralHeaderSign  As Long = &H2014B50
Private Const EndRecordSign      As Long = &H6054B50

'Base64 の文字
Private Const Base64Chars        As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

'シート名の長さの上限
Private Const MaxSheetNameLen    As Long = 31

'msoFalse
Private Const msoFalse           As Long = 0

'------ 変数 ------
Private TemplateFullPath As String
Private TemplateText     As String
Private UseFitToShape    As Boolean
Private StateJson        As String
Private ImageFullPath    As String
Private ImageBytes       As Variant
Private ImageIsJpeg      As Boolean
Private CrcTable(0 To 255) As Long
Private CrcTableReady      As Boolean



'***************************************************************************************************
'                                ■■■ プロパティメソッド ■■■
'***************************************************************************************************
'* 機能　　：雛形のフルパスを指定し、中身を読み込みます
'---------------------------------------------------------------------------------------------------
'* LET引数 ：WebView2ShapeTemplate.xml のフルパス
'---------------------------------------------------------------------------------------------------
'* 注意事項：・目印が 1 つでも欠けていたら、エラーにします
'***************************************************************************************************
Public Property Let TemplatePath(FullPath As String)
    Dim Text As String: Text = ReadUtf8File(FullPath)

    Dim Token As Variant
    For Each Token In Array(TokenHtml, TokenInitialState, TokenWebExtId, TokenSheetName, TokenShapeName, TokenAltText, PartStart, ImagePartPng)
        If InStr(1, Text, Token, vbBinaryCompare) = 0 Then
            Err.Raise vbObjectError + 513, "ExcelWebView2Shape.TemplatePath", "雛形に目印 " & Token & " がありません: " & FullPath
        End If
    Next

    TemplateFullPath = FullPath
    TemplateText = Text
End Property

Public Property Get TemplatePath() As String
    TemplatePath = TemplateFullPath
End Property

'***************************************************************************************************
'* 機能　　：html と body を図形いっぱい(100vw × 100vh)の大きさにする CSS を足すかを指定します
'---------------------------------------------------------------------------------------------------
'* LET引数 ：True で足す(既定)、False で HTML をそのまま入れる
'---------------------------------------------------------------------------------------------------
'* 機能説明：・web-previewer(HTML を描くページ)は、html に width:fit-content などを当てます。
'              中身の幅が決まらない HTML(position:absolute の要素だけ、canvas を親の幅に合わせる、など)は、幅が 0 になり何も見えません
'            ・True のときは、</head> の前(無ければ <body の前、それも無ければ先頭)に <style> を 1 つ足します
'***************************************************************************************************
Public Property Let FitToShape(Value As Boolean)
    UseFitToShape = Value
End Property

Public Property Get FitToShape() As Boolean
    FitToShape = UseFitToShape
End Property

'***************************************************************************************************
'* 機能　　：開いたときの状態(contentBlockInitialState)を指定します
'---------------------------------------------------------------------------------------------------
'* LET引数 ：JSON の文字列(既定は {})。空の文字列で {} に戻します
'***************************************************************************************************
Public Property Let InitialState(Json As String)
    If LenB(Json) = 0 Then
        StateJson = "{}"
    Else
        StateJson = Json
    End If
End Property

Public Property Get InitialState() As String
    InitialState = StateJson
End Property

'***************************************************************************************************
'* 機能　　：読み込み中や、Content Block を使えない Excel で、HTML の代わりに出す画像を指定します
'---------------------------------------------------------------------------------------------------
'* LET引数 ：PNG か JPEG のフルパス。空の文字列で、雛形の画像(薄い灰色)に戻します
'---------------------------------------------------------------------------------------------------
'* 機能説明：・webextension の snapshot と、mc:Fallback の画像が、同じ 1 枚を指しています
'            ・Let した時点で読み込み、PNG か JPEG かを中身(先頭のバイト)で見分けます
'* 注意事項：・図形いっぱいに引き伸ばして表示されます。図形と同じ縦横比の画像を使ってください
'            ・PNG / JPEG 以外はエラーにします
'***************************************************************************************************
Public Property Let ImagePath(FullPath As String)
    If LenB(FullPath) = 0 Then
        ImageFullPath = vbNullString
        ImageBytes = Empty
        ImageIsJpeg = False
        Exit Property
    End If

    If LenB(Dir$(FullPath)) = 0 Then
        Err.Raise vbObjectError + 517, "ExcelWebView2Shape.ImagePath", "画像がありません: " & FullPath
    End If
    If FileLen(FullPath) < 4 Then
        Err.Raise vbObjectError + 518, "ExcelWebView2Shape.ImagePath", "画像が空です: " & FullPath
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
        Err.Raise vbObjectError + 519, "ExcelWebView2Shape.ImagePath", "PNG か JPEG の画像を指定してください: " & FullPath
    End If

    ImageBytes = Bytes
    ImageIsJpeg = IsJpeg
    ImageFullPath = FullPath
End Property

Public Property Get ImagePath() As String
    ImagePath = ImageFullPath
End Property



'***************************************************************************************************
'                                ■■■ パブリックメソッド ■■■
'***************************************************************************************************
'* 機能　　：HTML の文字列を、TargetCell の位置に図形として差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだ図形(Shape)
'* 引数　　：TargetCell  図形の左上にするセル(Range)。このセルのシートに差し込みます
'            HtmlText    HTML(<!DOCTYPE html> から </html> まで)
'            Width       図形の幅(ポイント)
'            Height      図形の高さ(ポイント)
'            ShapeName   図形の名前(Excel は、同じシートに同じ名前の図形があっても、そのまま付けます)
'            AltText     代替テキスト。省略すると ShapeName と同じにします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・梱包用のシートを差し込み → 図形をコピー → TargetCell のシートに貼り付け → 梱包用のシートを消す、の順です
'* 注意事項：・クリップボードを使います。それまでクリップボードに入っていたものは消えます
'            ・一時ファイルは %TEMP% に書き、差し込んだら消します
'***************************************************************************************************
Public Function InsertHtml(TargetCell As Object, ByVal HtmlText As String, Optional ByVal Width As Single = 480, _
                           Optional ByVal Height As Single = 320, Optional ByVal ShapeName As String = DefaultShapeName, _
                           Optional ByVal AltText As String = vbNullString) As Object
    If TargetCell Is Nothing Then
        Err.Raise vbObjectError + 516, "ExcelWebView2Shape.InsertHtml", "差し込む位置(セル)がありません"
    End If
    CheckSize Width, Height

    Dim TargetSheet As Object: Set TargetSheet = TargetCell.Worksheet
    Dim TargetWorkbook As Object: Set TargetWorkbook = TargetSheet.Parent
    Dim App As Object: Set App = TargetWorkbook.Application

    '終わったら戻すもの
    Dim OldActiveWorkbook As Object: Set OldActiveWorkbook = App.ActiveWorkbook
    Dim OldActiveSheet As Object: Set OldActiveSheet = TargetWorkbook.ActiveSheet
    Dim OldScreenUpdating As Boolean: OldScreenUpdating = App.ScreenUpdating
    Dim OldDisplayAlerts As Boolean: OldDisplayAlerts = App.DisplayAlerts

    Dim PackSheet As Object, Pasted As Object
    On Error GoTo Cleanup
    App.ScreenUpdating = False
    TargetWorkbook.Activate

    '梱包用のシート(最後に足して、あとで消します)
    Dim PackName As String: PackName = PackSheetPrefix & Hex$(Int(Rnd * &H7FFFFFFF))
    Set PackSheet = AddSheetFromTemplate(TargetWorkbook, HtmlText, PackName, TargetWorkbook.Sheets(TargetWorkbook.Sheets.Count), ShapeName, AltText)
    If PackSheet.Shapes.Count = 0 Then
        Err.Raise vbObjectError + 540, "ExcelWebView2Shape.InsertHtml", "梱包用のシートに図形がありません(Excel が図形を読み込めませんでした)"
    End If

    '図形をコピーして、TargetCell のシートに貼り付ける
    Dim CountBefore As Long: CountBefore = TargetSheet.Shapes.Count
    PackSheet.Shapes(1).Copy
    TargetSheet.Activate
    TargetCell.Select
    TargetSheet.Paste
    If TargetSheet.Shapes.Count <> CountBefore + 1 Then
        Err.Raise vbObjectError + 541, "ExcelWebView2Shape.InsertHtml", "図形を貼り付けられませんでした"
    End If
    Set Pasted = TargetSheet.Shapes(TargetSheet.Shapes.Count)
    PlaceShape Pasted, TargetCell, Width, Height, ShapeName, AltText

Cleanup:
    Dim ErrNumber As Long: ErrNumber = Err.Number
    Dim ErrDescription As String: ErrDescription = Err.Description
    On Error Resume Next
    App.CutCopyMode = False
    If Not PackSheet Is Nothing Then
        App.DisplayAlerts = False
        PackSheet.Delete
        App.DisplayAlerts = OldDisplayAlerts
    End If
    If Not OldActiveSheet Is Nothing Then OldActiveSheet.Activate
    If Not OldActiveWorkbook Is Nothing Then
        If Not OldActiveWorkbook Is TargetWorkbook Then OldActiveWorkbook.Activate
    End If
    App.ScreenUpdating = OldScreenUpdating
    On Error GoTo 0
    If ErrNumber <> 0 Then Err.Raise ErrNumber, "ExcelWebView2Shape.InsertHtml", ErrDescription

    Set InsertHtml = Pasted
End Function

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を、TargetCell の位置に図形として差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだ図形(Shape)
'* 引数　　：HtmlFullPath HTML ファイルのフルパス。ほかは InsertHtml と同じ
'***************************************************************************************************
Public Function InsertHtmlFile(TargetCell As Object, ByVal HtmlFullPath As String, Optional ByVal Width As Single = 480, _
                               Optional ByVal Height As Single = 320, Optional ByVal ShapeName As String = DefaultShapeName, _
                               Optional ByVal AltText As String = vbNullString) As Object
    Set InsertHtmlFile = InsertHtml(TargetCell, ReadUtf8File(HtmlFullPath), Width, Height, ShapeName, AltText)
End Function

'***************************************************************************************************
'* 機能　　：HTML の図形が 1 つ載った、新しいシートとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだ図形(Shape)。シートは返り値の .Parent です
'* 引数　　：TargetWorkbook 差し込み先のブック
'            HtmlText       HTML
'            SheetName      新しいシートの名前(31 文字まで、: \ / ? * [ ] は不可)。同じ名前があると、Excel が「名前 (2)」のように付け直します
'            AfterSheet     このシートの後ろに差し込みます。省略すると最後のシートの後ろ
'            Width/Height/ShapeName/AltText  InsertHtml と同じ(図形は B2 に置きます)
'---------------------------------------------------------------------------------------------------
'* 機能説明：・クリップボードは使いません
'            ・差し込んだシートがアクティブになります
'***************************************************************************************************
Public Function InsertHtmlAsSheet(TargetWorkbook As Object, ByVal HtmlText As String, Optional ByVal SheetName As String = DefaultSheetName, _
                                  Optional AfterSheet As Object = Nothing, Optional ByVal Width As Single = 480, _
                                  Optional ByVal Height As Single = 320, Optional ByVal ShapeName As String = DefaultShapeName, _
                                  Optional ByVal AltText As String = vbNullString) As Object
    If TargetWorkbook Is Nothing Then
        Err.Raise vbObjectError + 516, "ExcelWebView2Shape.InsertHtmlAsSheet", "差し込み先のブックがありません"
    End If
    CheckSize Width, Height

    Dim Anchor As Object: Set Anchor = AfterSheet
    If Anchor Is Nothing Then Set Anchor = TargetWorkbook.Sheets(TargetWorkbook.Sheets.Count)

    Dim NewSheet As Object
    Set NewSheet = AddSheetFromTemplate(TargetWorkbook, HtmlText, SheetName, Anchor, ShapeName, AltText)
    If NewSheet.Shapes.Count = 0 Then
        Err.Raise vbObjectError + 540, "ExcelWebView2Shape.InsertHtmlAsSheet", "差し込んだシートに図形がありません(Excel が図形を読み込めませんでした)"
    End If

    Dim Placed As Object: Set Placed = NewSheet.Shapes(1)
    PlaceShape Placed, NewSheet.Range("B2"), Width, Height, ShapeName, AltText
    Set InsertHtmlAsSheet = Placed
End Function

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を、HTML の図形が 1 つ載った新しいシートとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだ図形(Shape)
'* 引数　　：HtmlFullPath HTML ファイルのフルパス。ほかは InsertHtmlAsSheet と同じ
'***************************************************************************************************
Public Function InsertHtmlFileAsSheet(TargetWorkbook As Object, ByVal HtmlFullPath As String, Optional ByVal SheetName As String = DefaultSheetName, _
                                      Optional AfterSheet As Object = Nothing, Optional ByVal Width As Single = 480, _
                                      Optional ByVal Height As Single = 320, Optional ByVal ShapeName As String = DefaultShapeName, _
                                      Optional ByVal AltText As String = vbNullString) As Object
    Set InsertHtmlFileAsSheet = InsertHtmlAsSheet(TargetWorkbook, ReadUtf8File(HtmlFullPath), SheetName, AfterSheet, Width, Height, ShapeName, AltText)
End Function

'***************************************************************************************************
'* 機能　　：HTML の図形が 1 つ載ったブック(xlsx)を書き出します
'---------------------------------------------------------------------------------------------------
'* 引数　　：HtmlText    HTML
'            SavePath    書き出す先のフルパス(.xlsx)。同じ名前のファイルがあれば上書きします
'            SheetName   シートの名前
'            ShapeName   図形の名前
'            AltText     代替テキスト。省略すると ShapeName と同じにします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・差し込むときに使う一時ファイルと同じものです。確認用に、そのまま Excel で開けます(図形は B2:I20 に置かれます)
'***************************************************************************************************
Public Sub SaveAsXlsx(ByVal HtmlText As String, ByVal SavePath As String, Optional ByVal SheetName As String = DefaultSheetName, _
                      Optional ByVal ShapeName As String = DefaultShapeName, Optional ByVal AltText As String = vbNullString)
    Dim Bytes() As Byte: Bytes = BuildZip(BuildXml(HtmlText, SheetName, ShapeName, AltText))

    Dim Position As Long: Position = InStrRev(SavePath, "\")
    If Position = 0 Then Err.Raise vbObjectError + 525, "ExcelWebView2Shape.SaveAsXlsx", "フルパスで指定してください: " & SavePath
    If LenB(Dir$(SavePath)) > 0 Then Kill SavePath

    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Converter.BytesToSaveFile Bytes, Left$(SavePath, Position - 1), Mid$(SavePath, Position + 1)
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：雛形から xlsx を作って一時ファイルに書き、Sheets.Add の Type 引数で差し込みます
'---------------------------------------------------------------------------------------------------
'* 返り値　：差し込んだシート
'***************************************************************************************************
Private Function AddSheetFromTemplate(TargetWorkbook As Object, ByVal HtmlText As String, ByVal SheetName As String, _
                                      ByVal Anchor As Object, ByVal ShapeName As String, ByVal AltText As String) As Object
    Dim TempPath As String
    TempPath = Environ$("TEMP") & "\" & TempFilePrefix & Format$(Now, "yyyymmddhhnnss") & "_" & Hex$(Int(Rnd * &H7FFFFFFF)) & ".xlsx"
    SaveAsXlsx HtmlText, TempPath, SheetName, ShapeName, AltText

    '差し込む(失敗しても一時ファイルは消す)
    Dim Added As Object
    On Error GoTo Cleanup
    Set Added = TargetWorkbook.Sheets.Add(After:=Anchor, Type:=TempPath)

Cleanup:
    Dim ErrNumber As Long: ErrNumber = Err.Number
    Dim ErrDescription As String: ErrDescription = Err.Description
    On Error Resume Next
    Kill TempPath
    On Error GoTo 0
    If ErrNumber <> 0 Then Err.Raise ErrNumber, "ExcelWebView2Shape.AddSheetFromTemplate", ErrDescription

    Set AddSheetFromTemplate = Added
End Function

'***************************************************************************************************
'* 機能　　：図形の位置・大きさ・名前・代替テキストを整えます
'***************************************************************************************************
Private Sub PlaceShape(ByVal Target As Object, ByVal TopLeftCell As Object, ByVal Width As Single, ByVal Height As Single, _
                       ByVal ShapeName As String, ByVal AltText As String)
    On Error Resume Next
    Target.LockAspectRatio = msoFalse
    On Error GoTo 0
    Target.Left = TopLeftCell.Left
    Target.Top = TopLeftCell.Top
    Target.Width = Width
    Target.Height = Height

    '名前を付けられなかったときは、Excel が付けた名前のままにします
    If LenB(ShapeName) > 0 Then
        On Error Resume Next
        Target.Name = ShapeName
        On Error GoTo 0
    End If
    If LenB(AltText) = 0 Then AltText = ShapeName
    Target.AlternativeText = AltText
End Sub

'***************************************************************************************************
'* 機能　　：雛形の目印を置き換えた XML(Flat OPC と同じ形)の文字列を作ります
'***************************************************************************************************
Private Function BuildXml(ByVal HtmlText As String, ByVal SheetName As String, ByVal ShapeName As String, ByVal AltText As String) As String
    If LenB(TemplateText) = 0 Then
        Err.Raise vbObjectError + 514, "ExcelWebView2Shape.BuildXml", "先に TemplatePath を指定してください"
    End If
    CheckSheetName SheetName

    Dim UseAltText As String: UseAltText = AltText
    If LenB(UseAltText) = 0 Then UseAltText = ShapeName

    Dim Html As String: Html = StripBom(HtmlText)
    If UseFitToShape Then Html = AddFitToShapeStyle(Html)

    Dim Xml As String: Xml = TemplateText
    If ImageIsJpeg Then
        Xml = Replace(Xml, ImagePartPng, ImagePartJpeg, , , vbBinaryCompare)
        Xml = Replace(Xml, ImageTargetPng, ImageTargetJpeg, , , vbBinaryCompare)
    End If
    Xml = Replace(Xml, TokenHtml, XmlEscape(ToJsonString(Html)), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenInitialState, XmlEscape(ToJsonString(StateJson)), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenWebExtId, NewGuidText(), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenSheetName, XmlEscape(SheetName), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenShapeName, XmlEscape(ShapeName), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenAltText, XmlEscape(UseAltText), , , vbBinaryCompare)
    BuildXml = Xml
End Function

'***************************************************************************************************
'* 機能　　：雛形(目印を置き換えたもの)を部品に分け、無圧縮の zip のバイト列にします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・<pkg:part pkg:name="/..." pkg:contentType="..."> の中の <pkg:xmlData>(XML)か <pkg:binaryData>(Base64)を取り出します
'            ・画像の部品は、ImagePath があればその中身に差し替えます
'            ・[Content_Types].xml は、各部品の pkg:contentType から作って、先頭に入れます
'            ・zip の形：[見出し 30 バイト + 名前 + 中身] × 部品の数 → [目次 46 バイト + 名前] × 部品の数 → [終わり 22 バイト]
'***************************************************************************************************
Private Function BuildZip(ByVal Xml As String) As Byte()
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion

    '部品を取り出す(0 番目は [Content_Types].xml の場所として空けておく)
    Dim Names() As String, BodyBytes() As Variant
    ReDim Names(0 To 0): ReDim BodyBytes(0 To 0)
    Dim Overrides As String
    Dim Count As Long: Count = 1
    Dim Position As Long: Position = InStr(1, Xml, PartStart, vbBinaryCompare)
    Do While Position > 0
        Dim PartName As String: PartName = AttributeValue(Xml, Position, PartNameAttr)
        Dim PartType As String: PartType = AttributeValue(Xml, Position, PartTypeAttr)
        Dim Finish As Long: Finish = InStr(Position, Xml, PartEnd, vbBinaryCompare)
        If Finish = 0 Then Err.Raise vbObjectError + 526, "ExcelWebView2Shape.BuildZip", "雛形の部品 " & PartName & " が閉じていません"

        ReDim Preserve Names(0 To Count): ReDim Preserve BodyBytes(0 To Count)
        Names(Count) = Mid$(PartName, 2)

        Dim DataStart As Long: DataStart = InStr(Position, Xml, XmlDataStart, vbBinaryCompare)
        If DataStart > 0 And DataStart < Finish Then
            Dim DataEnd As Long: DataEnd = InStr(DataStart, Xml, XmlDataEnd, vbBinaryCompare)
            BodyBytes(Count) = Converter.BytesFromString(XmlDeclaration & Mid$(Xml, DataStart + Len(XmlDataStart), DataEnd - DataStart - Len(XmlDataStart)))
        ElseIf IsArray(ImageBytes) And (PartName = ImagePartPathPng Or PartName = ImagePartPathJpeg) Then
            BodyBytes(Count) = ImageBytes
        Else
            DataStart = InStr(Position, Xml, BinaryDataStart, vbBinaryCompare)
            If DataStart = 0 Or DataStart > Finish Then
                Err.Raise vbObjectError + 527, "ExcelWebView2Shape.BuildZip", "雛形の部品 " & PartName & " に中身がありません"
            End If
            DataEnd = InStr(DataStart, Xml, BinaryDataEnd, vbBinaryCompare)
            BodyBytes(Count) = FromBase64(Mid$(Xml, DataStart + Len(BinaryDataStart), DataEnd - DataStart - Len(BinaryDataStart)))
        End If

        If PartType <> RelsContentType And PartType <> XmlContentType Then
            Overrides = Overrides & "<Override PartName=""" & PartName & """ ContentType=""" & PartType & """/>"
        End If
        Count = Count + 1

        Position = InStr(Finish, Xml, PartStart, vbBinaryCompare)
    Loop
    If Count = 1 Then Err.Raise vbObjectError + 528, "ExcelWebView2Shape.BuildZip", "雛形に部品がありません"

    Names(0) = "[Content_Types].xml"
    BodyBytes(0) = Converter.BytesFromString(XmlDeclaration & "<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">" & _
                   "<Default Extension=""rels"" ContentType=""" & RelsContentType & """/>" & _
                   "<Default Extension=""xml"" ContentType=""" & XmlContentType & """/>" & Overrides & "</Types>")

    '名前を UTF-8 のバイト列にして、全体の大きさを求める
    Dim NameBytes() As Variant, Crcs() As Long
    ReDim NameBytes(0 To Count - 1): ReDim Crcs(0 To Count - 1)
    Dim Total As Long
    Dim i As Long
    For i = 0 To Count - 1
        NameBytes(i) = Converter.BytesFromString(Names(i))
        Crcs(i) = Crc32(BodyBytes(i))
        Total = Total + 30 + 46 + 2 * ByteLength(NameBytes(i)) + ByteLength(BodyBytes(i))
    Next
    Total = Total + 22

    '並べる
    Dim Buffer() As Byte: ReDim Buffer(0 To Total - 1)
    Dim Offsets() As Long: ReDim Offsets(0 To Count - 1)
    Dim Cursor As Long
    For i = 0 To Count - 1
        Offsets(i) = Cursor
        WriteHeader Buffer, Cursor, False, NameBytes(i), ByteLength(BodyBytes(i)), Crcs(i), 0
        Cursor = Cursor + 30
        Cursor = CopyBytes(Buffer, Cursor, NameBytes(i))
        Cursor = CopyBytes(Buffer, Cursor, BodyBytes(i))
    Next

    Dim CentralStart As Long: CentralStart = Cursor
    For i = 0 To Count - 1
        WriteHeader Buffer, Cursor, True, NameBytes(i), ByteLength(BodyBytes(i)), Crcs(i), Offsets(i)
        Cursor = Cursor + 46
        Cursor = CopyBytes(Buffer, Cursor, NameBytes(i))
    Next

    '終わり(End of central directory)
    PutNumber Buffer, Cursor, EndRecordSign, 4
    PutNumber Buffer, Cursor + 8, Count, 2
    PutNumber Buffer, Cursor + 10, Count, 2
    PutNumber Buffer, Cursor + 12, Cursor - CentralStart, 4
    PutNumber Buffer, Cursor + 16, CentralStart, 4

    BuildZip = Buffer
End Function

'***************************************************************************************************
'* 機能　　：zip の見出し(部品の前に置く 30 バイト、または目次の 46 バイト)を書きます
'---------------------------------------------------------------------------------------------------
'* 機能説明：・無圧縮(方式 0)、名前は UTF-8(フラグ 0x0800)、日時は 1980/01/01 00:00 にします
'***************************************************************************************************
Private Sub WriteHeader(Buffer() As Byte, ByVal Position As Long, ByVal IsCentral As Boolean, ByVal NameBytes As Variant, _
                        ByVal Size As Long, ByVal Crc As Long, ByVal LocalOffset As Long)
    '目次は、先頭に「作った版」の 2 バイトが入るぶん、後ろへずれます
    Dim Shift As Long
    If IsCentral Then
        PutNumber Buffer, Position, CentralHeaderSign, 4
        PutNumber Buffer, Position + 4, 20, 2
        Shift = 2
    Else
        PutNumber Buffer, Position, LocalHeaderSign, 4
    End If

    PutNumber Buffer, Position + Shift + 4, 20, 2              '展開に要る版
    PutNumber Buffer, Position + Shift + 6, &H800, 2           'フラグ(名前は UTF-8)
    PutNumber Buffer, Position + Shift + 8, 0, 2               '方式(無圧縮)
    PutNumber Buffer, Position + Shift + 10, 0, 2              '時刻
    PutNumber Buffer, Position + Shift + 12, &H21, 2           '日付(1980/01/01)
    PutNumber Buffer, Position + Shift + 14, Crc, 4
    PutNumber Buffer, Position + Shift + 18, Size, 4           '圧縮後の大きさ
    PutNumber Buffer, Position + Shift + 22, Size, 4           '元の大きさ
    PutNumber Buffer, Position + Shift + 26, ByteLength(NameBytes), 2

    If IsCentral Then PutNumber Buffer, Position + 42, LocalOffset, 4
End Sub

'***************************************************************************************************
'* 機能　　：数値を、リトルエンディアンで Size バイト書きます
'***************************************************************************************************
Private Sub PutNumber(Buffer() As Byte, ByVal Position As Long, ByVal Value As Long, ByVal Size As Long)
    Dim i As Long
    For i = 0 To Size - 1
        Buffer(Position + i) = CByte(Value And &HFF&)
        Value = ShiftRight(Value, 8)
    Next
End Sub

'***************************************************************************************************
'* 機能　　：Bytes を Buffer の Position から書き、書き終えた次の位置を返します
'***************************************************************************************************
Private Function CopyBytes(Buffer() As Byte, ByVal Position As Long, ByVal Bytes As Variant) As Long
    Dim i As Long
    For i = LBound(Bytes) To UBound(Bytes)
        Buffer(Position) = Bytes(i)
        Position = Position + 1
    Next
    CopyBytes = Position
End Function

'***************************************************************************************************
'* 機能　　：バイト配列の長さを返します(部品はどれも空になりません)
'***************************************************************************************************
Private Function ByteLength(ByVal Bytes As Variant) As Long
    ByteLength = UBound(Bytes) - LBound(Bytes) + 1
End Function

'***************************************************************************************************
'* 機能　　：CRC32(zip と同じもの)を求めます
'***************************************************************************************************
Private Function Crc32(ByVal Bytes As Variant) As Long
    If Not CrcTableReady Then
        Dim n As Long, k As Long, c As Long
        For n = 0 To 255
            c = n
            For k = 1 To 8
                If (c And 1) <> 0 Then
                    c = &HEDB88320 Xor ShiftRight(c, 1)
                Else
                    c = ShiftRight(c, 1)
                End If
            Next
            CrcTable(n) = c
        Next
        CrcTableReady = True
    End If

    Dim Crc As Long: Crc = &HFFFFFFFF
    Dim i As Long
    For i = LBound(Bytes) To UBound(Bytes)
        Crc = CrcTable((Crc Xor Bytes(i)) And &HFF&) Xor ShiftRight(Crc, 8)
    Next
    Crc32 = Not Crc
End Function

'***************************************************************************************************
'* 機能　　：符号なしとみなして、右へ Bits ビットずらします(Bits は 1 か 8)
'***************************************************************************************************
Private Function ShiftRight(ByVal Value As Long, ByVal Bits As Long) As Long
    If Bits = 1 Then
        ShiftRight = ((Value And &HFFFFFFFE) \ 2) And &H7FFFFFFF
    Else
        ShiftRight = ((Value And &HFFFFFF00) \ &H100&) And &HFFFFFF
    End If
End Function

'***************************************************************************************************
'* 機能　　：Base64 の文字列をバイト列にします(改行・空白は読み飛ばします)
'***************************************************************************************************
Private Function FromBase64(ByVal Text As String) As Byte()
    Dim Clean As String: Clean = Replace(Replace(Replace(Replace(Text, vbCr, ""), vbLf, ""), " ", ""), vbTab, "")
    If Len(Clean) = 0 Or (Len(Clean) Mod 4) <> 0 Then
        Err.Raise vbObjectError + 529, "ExcelWebView2Shape.FromBase64", "雛形の画像(Base64)の長さが正しくありません"
    End If

    Dim Pad As Long
    If Right$(Clean, 2) = "==" Then
        Pad = 2
    ElseIf Right$(Clean, 1) = "=" Then
        Pad = 1
    End If

    Dim OutLength As Long: OutLength = (Len(Clean) \ 4) * 3 - Pad
    Dim Result() As Byte: ReDim Result(0 To OutLength - 1)
    Dim i As Long, j As Long, k As Long, Value As Long, Digit As Long
    For i = 1 To Len(Clean) Step 4
        Value = 0
        For k = 0 To 3
            Digit = InStr(1, Base64Chars, Mid$(Clean, i + k, 1), vbBinaryCompare) - 1
            If Digit < 0 Then Digit = 0
            Value = Value * 64 + Digit
        Next
        If j < OutLength Then Result(j) = (Value \ &H10000) And &HFF&
        If j + 1 < OutLength Then Result(j + 1) = (Value \ &H100&) And &HFF&
        If j + 2 < OutLength Then Result(j + 2) = Value And &HFF&
        j = j + 3
    Next
    FromBase64 = Result
End Function

'***************************************************************************************************
'* 機能　　：Position から始まる要素の、属性 Attr(name=" まで含めて渡す)の値を返します
'***************************************************************************************************
Private Function AttributeValue(ByVal Xml As String, ByVal Position As Long, ByVal Attr As String) As String
    Dim TagEnd As Long: TagEnd = InStr(Position, Xml, ">", vbBinaryCompare)
    Dim ValueStart As Long: ValueStart = InStr(Position, Xml, Attr, vbBinaryCompare)
    If ValueStart = 0 Or ValueStart > TagEnd Then
        Err.Raise vbObjectError + 530, "ExcelWebView2Shape.AttributeValue", "雛形の部品に " & Attr & " がありません"
    End If
    ValueStart = ValueStart + Len(Attr)
    AttributeValue = Mid$(Xml, ValueStart, InStr(ValueStart, Xml, """", vbBinaryCompare) - ValueStart)
End Function

'***************************************************************************************************
'* 機能　　：図形の大きさが正しいかを確かめます(正しくなければエラー)
'***************************************************************************************************
Private Sub CheckSize(ByVal Width As Single, ByVal Height As Single)
    If Width <= 0 Or Height <= 0 Then
        Err.Raise vbObjectError + 531, "ExcelWebView2Shape.CheckSize", "図形の幅と高さは 0 より大きくしてください: " & Width & " x " & Height
    End If
End Sub

'***************************************************************************************************
'* 機能　　：シート名として使えるかを確かめます(使えなければエラー)
'***************************************************************************************************
Private Sub CheckSheetName(ByVal SheetName As String)
    If LenB(SheetName) = 0 Or Len(SheetName) > MaxSheetNameLen Then
        Err.Raise vbObjectError + 532, "ExcelWebView2Shape.CheckSheetName", "シートの名前は 1～" & MaxSheetNameLen & " 文字にしてください: " & SheetName
    End If

    Dim Ch As Variant
    For Each Ch In Array(":", "\", "/", "?", "*", "[", "]")
        If InStr(1, SheetName, Ch, vbBinaryCompare) > 0 Then
            Err.Raise vbObjectError + 533, "ExcelWebView2Shape.CheckSheetName", "シートの名前に " & Ch & " は使えません: " & SheetName
        End If
    Next
    If Left$(SheetName, 1) = "'" Or Right$(SheetName, 1) = "'" Then
        Err.Raise vbObjectError + 534, "ExcelWebView2Shape.CheckSheetName", "シートの名前の最初と最後に ' は使えません: " & SheetName
    End If
End Sub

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
'* 機能　　：HTML に FitToShapeStyle を足します
'---------------------------------------------------------------------------------------------------
'* 機能説明：・</head> の前に足します。</head> が無ければ <body の前、それも無ければ先頭に足します
'***************************************************************************************************
Private Function AddFitToShapeStyle(ByVal Html As String) As String
    Dim Position As Long
    Position = InStr(1, Html, "</head>", vbTextCompare)
    If Position = 0 Then Position = InStr(1, Html, "<body", vbTextCompare)

    If Position = 0 Then
        AddFitToShapeStyle = FitToShapeStyle & Html
    Else
        AddFitToShapeStyle = Left$(Html, Position - 1) & FitToShapeStyle & Mid$(Html, Position)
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
'* 機能説明：・webextension の id に使います。同じブックにいくつ入れても重ならないように、毎回作ります
'***************************************************************************************************
Private Function NewGuidText() As String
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
        Err.Raise vbObjectError + 515, "ExcelWebView2Shape", "ファイルがありません: " & FullPath
    End If

    Dim Position As Long: Position = InStrRev(FullPath, "\")
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Dim Bytes() As Byte: Bytes = Converter.BytesFromSavedFile(Left$(FullPath, Position - 1), Mid$(FullPath, Position + 1))
    ReadUtf8File = StripBom(Converter.BytesToString(Bytes))
End Function



'***************************************************************************************************
'                           ■■■ クラス構築時プロシージャ ■■■
'***************************************************************************************************
Private Sub Class_Initialize()
    Randomize
    UseFitToShape = True
    StateJson = "{}"
End Sub
