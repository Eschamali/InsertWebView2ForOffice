VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ExcelInteractiveCanvas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'***************************************************************************************************
'       自作の HTML を、Excel の「キャンバス」(workbook.dashboards)として差し込むための Class です
'                   Office.js も CDP も使わず、VBA の標準メソッドだけで差し込みます
'***************************************************************************************************
'* 機能　　：雛形(InteractiveCanvasTemplate.xml)の目印を HTML などに置き換え、xlsx(無圧縮の zip)に組んで一時ファイルに書き出し、
'            Sheets.Add の Type 引数(雛形のブック)に渡して差し込みます
'
'                このClass
'            ・TemplatePath                                  雛形のフルパス(読み書き)。Let した時点で読み込みます
'            ・InsertHtml(Workbook, HtmlText, ...)           HTML の文字列を、キャンバスとして差し込みます(データ連携も付けられます)
'            ・InsertHtmlFile(Workbook, HtmlPath, ...)       HTML ファイル(UTF-8)を、キャンバスとして差し込みます
'            ・SaveAsXlsx(HtmlText, CanvasName, SavePath, ...) キャンバス 1 つだけのブック(xlsx)を書き出すだけ(確認用)
'---------------------------------------------------------------------------------------------------
'* 使い方　：Dim Builder As ExcelInteractiveCanvas: Set Builder = New ExcelInteractiveCanvas
'            Builder.TemplatePath = ThisWorkbook.Path & "\InteractiveCanvasTemplate.xml"
'            Builder.InsertHtmlFile ActiveWorkbook, "C:\work\chart.html", "売上の推移"
'
'            'データ連携(キーが "name" と "address" の Dictionary の配列)
'            Dim Bindings(0) As Dictionary: Set Bindings(0) = New Dictionary
'            Bindings(0).Add "name", "sales": Bindings(0).Add "address", "キャンバス用サンプル!A1:F13"
'            Builder.InsertHtmlFile ActiveWorkbook, "C:\work\chart.html", "売上の推移", Bindings
'---------------------------------------------------------------------------------------------------
'* 詳細説明：・キャンバスの器は「グラフシート」です。グラフシートの中に、新しい形式のグラフ(chartEx)があり、
'              その <cx:dashboard> の <cx:artifact type="html"> に HTML がそのまま(XML のエスケープだけして)入っています
'            ・Excel は、PowerPoint の Flat OPC(テキストの XML 1 つ)を読めません。なので雛形は Flat OPC と同じ形で持っておき、
'              差し込むときに部品へ分けて、無圧縮の zip(xlsx)に組み直します。zip は CRC32 を計算して並べるだけなので、API は使いません
'            ・Sheets.Add の Type 引数に xlsx を渡すと、そのブックのシートが(キャンバスも含めて)まるごと入ります。
'              差し込み先のブックは、開いたままで構いません
'* 注意事項：・描画されるのは、キャンバスを持っている Excel for Microsoft 365 だけのはずです(Windows 版でのみ確認)。
'              持っていない Excel では、「このビジュアルは、お使いのバージョンの Excel では利用できません」と出ます
'            ・差し込んだキャンバスは、VBA(COM)の Sheets / Charts には出てきません。名前の変更・削除・HTML の書き換えは VBA からはできないので、
'              手作業か、Office.js(workbook.dashboards)で行ってください
'            ・同じ名前のシートがあると、Excel が「名前 (2)」のように付け直します
'            ・Excel は、データ連携(binding)が 1 つも無いキャンバスを受け付けません。DataBindings を省略すると、何も指さない(#REF!)連携 "unused" を 1 つ入れます
'            ・データ連携の範囲は、雛形の中ではまだ無いシートを指すので、Excel が「外部リンク」とみなして更新を聞いてきます。
'              差し込む間だけ Application.AskToUpdateLinks を False にして、聞かれないようにしています(差し込み後に外部リンクは残りません)
'            ・テーブル名・名前を渡したときは、差し込む時点のセル範囲にします(テーブルが伸びても、範囲は伸びません)
'            ・CharacterCodeConversion.cls が必要です
'***************************************************************************************************
Option Explicit



'***************************************************************************************************
'                            ■■■ 必要なクラス変数/定数宣言 ■■■
'***************************************************************************************************
'------ 定数 ------
'雛形の中の目印
Private Const TokenHtml         As String = "{{CanvasHtml}}"
Private Const TokenCanvasName   As String = "{{CanvasName}}"
Private Const TokenChartData    As String = "{{CanvasChartData}}"
Private Const TokenBindings     As String = "{{CanvasBindings}}"

'データ連携を省略したときに入れる、何も指さない連携
Private Const UnusedBindingName As String = "unused"
Private Const UnusedFormula     As String = "#REF!"

'Application.ConvertFormula で、セル番地を絶対参照($A$1)にするための値
Private Const xlA1Style         As Long = 1
Private Const xlAbsoluteRef     As Long = 1

'一時ファイルの名前の頭
Private Const TempFilePrefix    As String = "ExcelInteractiveCanvas_"

'雛形(Flat OPC と同じ形)を部品に分けるための目印
Private Const PartStart         As String = "<pkg:part "
Private Const PartNameAttr      As String = "pkg:name="""
Private Const PartTypeAttr      As String = "pkg:contentType="""
Private Const XmlDataStart      As String = "<pkg:xmlData>"
Private Const XmlDataEnd        As String = "</pkg:xmlData>"

'部品の先頭に付ける XML 宣言
Private Const XmlDeclaration    As String = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" & vbCrLf

'[Content_Types].xml で Default にする種類
Private Const RelsContentType   As String = "application/vnd.openxmlformats-package.relationships+xml"
Private Const XmlContentType    As String = "application/xml"

'zip の見出しの署名
Private Const LocalHeaderSign   As Long = &H4034B50
Private Const CentralHeaderSign As Long = &H2014B50
Private Const EndRecordSign     As Long = &H6054B50

'キャンバス(シート)の名前の長さの上限
Private Const MaxCanvasNameLen  As Long = 31

'------ 変数 ------
Private TemplateFullPath As String
Private TemplateText     As String
Private CrcTable(0 To 255) As Long
Private CrcTableReady      As Boolean



'***************************************************************************************************
'                                ■■■ プロパティメソッド ■■■
'***************************************************************************************************
'* 機能　　：雛形のフルパスを指定し、中身を読み込みます
'---------------------------------------------------------------------------------------------------
'* LET引数 ：InteractiveCanvasTemplate.xml のフルパス
'---------------------------------------------------------------------------------------------------
'* 注意事項：・目印が 1 つでも欠けていたら、エラーにします
'***************************************************************************************************
Public Property Let TemplatePath(FullPath As String)
    Dim Text As String: Text = ReadUtf8File(FullPath)

    Dim Token As Variant
    For Each Token In Array(TokenHtml, TokenCanvasName, TokenChartData, TokenBindings, PartStart, XmlDataStart)
        If InStr(1, Text, Token, vbBinaryCompare) = 0 Then
            Err.Raise vbObjectError + 513, "ExcelInteractiveCanvas.TemplatePath", "雛形に目印 " & Token & " がありません: " & FullPath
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
'* 機能　　：HTML の文字列を、キャンバスとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 引数　　：TargetWorkbook 差し込み先のブック(開いたままで構いません)
'            HtmlText       HTML(<!DOCTYPE html> から </html> まで)
'            CanvasName     キャンバスの名前(シート見出しに出ます)。シート名と同じ決まり(31 文字まで、: \ / ? * [ ] は不可)
'            DataBindings   データ連携。Dictionary の配列(各要素のキーは "name" と "address")。省略すると、何も指さない連携 "unused" だけ
'                           name    HTML から getDataBindingValue('name') で読む名前
'                           address "シート名!A1:F13" の形の範囲、またはテーブル名・名前(差し込み先のブックのもの)
'            AfterSheet     このシートの後ろに差し込みます。省略すると、最後のシート(VBA から見えるもの)の後ろ
'---------------------------------------------------------------------------------------------------
'* 注意事項：・一時ファイルは %TEMP% に書き、差し込んだら消します
'            ・差し込んだキャンバスがアクティブになります
'            ・差し込む間だけ Application.AskToUpdateLinks を False にします(終わったら元に戻します)
'***************************************************************************************************
Public Sub InsertHtml(TargetWorkbook As Object, ByVal HtmlText As String, Optional ByVal CanvasName As String = "キャンバス", _
                      Optional DataBindings As Variant, Optional AfterSheet As Object = Nothing)
    If TargetWorkbook Is Nothing Then
        Err.Raise vbObjectError + 516, "ExcelInteractiveCanvas.InsertHtml", "差し込み先のブックがありません"
    End If

    '一時ファイルに書き出す(拡張子は .xlsx にします)
    Dim TempPath As String
    TempPath = Environ$("TEMP") & "\" & TempFilePrefix & Format$(Now, "yyyymmddhhnnss") & "_" & Hex$(Int(Rnd * &H7FFFFFFF)) & ".xlsx"
    SaveAsXlsx HtmlText, CanvasName, TempPath, DataBindings, TargetWorkbook

    'データ連携の範囲を、外部リンクとして更新するかを聞かれないようにする
    Dim App As Object: Set App = TargetWorkbook.Application
    Dim OldAskToUpdateLinks As Boolean: OldAskToUpdateLinks = App.AskToUpdateLinks

    '差し込む(失敗しても、設定を戻して一時ファイルは消す)
    On Error GoTo Cleanup
    App.AskToUpdateLinks = False
    Dim Anchor As Object: Set Anchor = AfterSheet
    If Anchor Is Nothing Then
        If TargetWorkbook.Sheets.Count > 0 Then Set Anchor = TargetWorkbook.Sheets(TargetWorkbook.Sheets.Count)
    End If
    If Anchor Is Nothing Then
        TargetWorkbook.Sheets.Add Type:=TempPath
    Else
        TargetWorkbook.Sheets.Add After:=Anchor, Type:=TempPath
    End If

Cleanup:
    Dim ErrNumber As Long: ErrNumber = Err.Number
    Dim ErrDescription As String: ErrDescription = Err.Description
    On Error Resume Next
    App.AskToUpdateLinks = OldAskToUpdateLinks
    Kill TempPath
    On Error GoTo 0
    If ErrNumber <> 0 Then Err.Raise ErrNumber, "ExcelInteractiveCanvas.InsertHtml", ErrDescription
End Sub

'***************************************************************************************************
'* 機能　　：HTML ファイル(UTF-8)を、キャンバスとして差し込みます
'---------------------------------------------------------------------------------------------------
'* 引数　　：HtmlFullPath HTML ファイルのフルパス。ほかは InsertHtml と同じ
'***************************************************************************************************
Public Sub InsertHtmlFile(TargetWorkbook As Object, ByVal HtmlFullPath As String, Optional ByVal CanvasName As String = "キャンバス", _
                          Optional DataBindings As Variant, Optional AfterSheet As Object = Nothing)
    InsertHtml TargetWorkbook, ReadUtf8File(HtmlFullPath), CanvasName, DataBindings, AfterSheet
End Sub

'***************************************************************************************************
'* 機能　　：キャンバス 1 つだけのブック(xlsx)を書き出します
'---------------------------------------------------------------------------------------------------
'* 引数　　：HtmlText    HTML
'            CanvasName  キャンバスの名前
'            SavePath    書き出す先のフルパス(.xlsx)。同じ名前のファイルがあれば上書きします
'            DataBindings    InsertHtml と同じ
'            SourceWorkbook  DataBindings の address を確かめ、テーブル名・名前をセル範囲にするためのブック。
'                            省略したときは、address を "シート名!A1:F13" の形で渡してください(そのまま入れます)
'---------------------------------------------------------------------------------------------------
'* 機能説明：・InsertHtml が使う一時ファイルと同じものです。確認用に、そのまま Excel で開けます
'***************************************************************************************************
Public Sub SaveAsXlsx(ByVal HtmlText As String, ByVal CanvasName As String, ByVal SavePath As String, _
                      Optional DataBindings As Variant, Optional SourceWorkbook As Object = Nothing)
    If LenB(TemplateText) = 0 Then
        Err.Raise vbObjectError + 514, "ExcelInteractiveCanvas.SaveAsXlsx", "先に TemplatePath を指定してください"
    End If
    CheckCanvasName CanvasName

    Dim ChartDataXml As String, BindingsXml As String
    BuildBindingsXml SourceWorkbook, ChartDataXml, BindingsXml, DataBindings

    Dim Xml As String: Xml = TemplateText
    Xml = Replace(Xml, TokenHtml, XmlEscape(StripBom(HtmlText)), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenCanvasName, XmlEscape(CanvasName), , , vbBinaryCompare)
    Xml = Replace(Xml, TokenChartData, ChartDataXml, , , vbBinaryCompare)
    Xml = Replace(Xml, TokenBindings, BindingsXml, , , vbBinaryCompare)

    Dim Bytes() As Byte: Bytes = BuildZip(Xml)

    Dim Position As Long: Position = InStrRev(SavePath, "\")
    If Position = 0 Then Err.Raise vbObjectError + 525, "ExcelInteractiveCanvas.SaveAsXlsx", "フルパスで指定してください: " & SavePath
    If LenB(Dir$(SavePath)) > 0 Then Kill SavePath

    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion
    Converter.BytesToSaveFile Bytes, Left$(SavePath, Position - 1), Mid$(SavePath, Position + 1)
End Sub



'***************************************************************************************************
'                            ■■■ プライベートメソッド ■■■
'***************************************************************************************************
'* 機能　　：データ連携から、<cx:chartData> と <cx:bindings> の中身を作ります
'---------------------------------------------------------------------------------------------------
'* 引数　　：DataBindings    Dictionary の配列(キーは "name" と "address")。省略・空なら "unused"(#REF!)だけ
'            SourceWorkbook  address を確かめるブック(Nothing なら確かめずに、そのまま入れます)
'            ChartDataXml    (戻り)<cx:data id="0"><cx:strDim type="cat"><cx:f>'シート'!$A$1:$F$13</cx:f></cx:strDim></cx:data> …
'            BindingsXml     (戻り)<cx:binding name="sales" id="0" type="cat" /> …
'---------------------------------------------------------------------------------------------------
'* 機能説明：・Copilot や Office.js(dashboards.add)が作ったキャンバスと同じく、連携 1 つに data を 1 つ、同じ id で対応させます
'            ・<cx:f> に書いた範囲は、Excel が差し込むときに、隠し名前(_xlchart.v7.N)に置き換えます
'***************************************************************************************************
Private Sub BuildBindingsXml(SourceWorkbook As Object, ByRef ChartDataXml As String, ByRef BindingsXml As String, Optional DataBindings As Variant)
    Dim Names As Collection: Set Names = New Collection
    Dim Formulas As Collection: Set Formulas = New Collection

    Dim HasBindings As Boolean
    If Not IsMissing(DataBindings) Then HasBindings = Not IsEmpty(DataBindings)
    If HasBindings Then
        If Not IsArray(DataBindings) Then
            Err.Raise vbObjectError + 532, "ExcelInteractiveCanvas.BuildBindingsXml", "DataBindings は Dictionary の配列で渡してください"
        End If

        Dim i As Long
        For i = LBound(DataBindings) To UBound(DataBindings)
            If Not IsObject(DataBindings(i)) Then
                Err.Raise vbObjectError + 533, "ExcelInteractiveCanvas.BuildBindingsXml", "DataBindings(" & i & ") が Dictionary ではありません"
            End If
            Dim Binding As Object: Set Binding = DataBindings(i)
            If Binding Is Nothing Then
                Err.Raise vbObjectError + 533, "ExcelInteractiveCanvas.BuildBindingsXml", "DataBindings(" & i & ") が Nothing です"
            End If
            If Not (Binding.Exists("name") And Binding.Exists("address")) Then
                Err.Raise vbObjectError + 534, "ExcelInteractiveCanvas.BuildBindingsXml", "DataBindings(" & i & ") に ""name"" か ""address"" がありません"
            End If

            Dim BindingName As String: BindingName = CStr(Binding.Item("name"))
            If LenB(BindingName) = 0 Then
                Err.Raise vbObjectError + 535, "ExcelInteractiveCanvas.BuildBindingsXml", "DataBindings(" & i & ") の name が空です"
            End If
            Dim Known As Variant
            For Each Known In Names
                If StrComp(Known, BindingName, vbTextCompare) = 0 Then
                    Err.Raise vbObjectError + 536, "ExcelInteractiveCanvas.BuildBindingsXml", "DataBindings の name が重なっています: " & BindingName
                End If
            Next

            Names.Add BindingName
            Formulas.Add BindingFormula(SourceWorkbook, CStr(Binding.Item("address")))
        Next
    End If

    '1 つも無ければ、何も指さない連携を入れる(Excel は連携が 0 個のキャンバスを受け付けません)
    If Names.Count = 0 Then
        Names.Add UnusedBindingName
        Formulas.Add UnusedFormula
    End If

    ChartDataXml = vbNullString
    BindingsXml = vbNullString
    Dim Index As Long
    For Index = 1 To Names.Count
        ChartDataXml = ChartDataXml & "<cx:data id=""" & (Index - 1) & """><cx:strDim type=""cat""><cx:f>" & _
                       XmlEscape(Formulas(Index)) & "</cx:f></cx:strDim></cx:data>"
        BindingsXml = BindingsXml & "<cx:binding name=""" & XmlEscape(Names(Index)) & """ id=""" & (Index - 1) & """ type=""cat"" />"
    Next
End Sub

'***************************************************************************************************
'* 機能　　：データ連携の address を、'シート名'!$A$1:$F$13 の形の参照にします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・"シート名!A1:F13" の形なら、シート名を ' で囲み、番地を絶対参照にします。
'              SourceWorkbook があれば、そのシートと範囲があるかも確かめます
'            ・! が無いときは、SourceWorkbook のテーブル名、無ければ名前として探し、そのセル範囲にします
'***************************************************************************************************
Private Function BindingFormula(SourceWorkbook As Object, ByVal Address As String) As String
    Dim Target As Object
    Dim Bang As Long: Bang = InStrRev(Address, "!")

    If Bang > 0 Then
        Dim SheetName As String: SheetName = Left$(Address, Bang - 1)
        If Len(SheetName) >= 2 And Left$(SheetName, 1) = "'" And Right$(SheetName, 1) = "'" Then
            SheetName = Replace(Mid$(SheetName, 2, Len(SheetName) - 2), "''", "'")
        End If
        Dim CellPart As String: CellPart = Mid$(Address, Bang + 1)

        If SourceWorkbook Is Nothing Then
            BindingFormula = QuoteSheetName(SheetName) & "!" & Application.ConvertFormula(CellPart, xlA1Style, xlA1Style, xlAbsoluteRef)
            Exit Function
        End If

        On Error Resume Next
        Set Target = SourceWorkbook.Worksheets(SheetName).Range(CellPart)
        On Error GoTo 0
        If Target Is Nothing Then
            Err.Raise vbObjectError + 537, "ExcelInteractiveCanvas.BindingFormula", "データ連携の範囲が見つかりません: " & Address
        End If
    Else
        If SourceWorkbook Is Nothing Then
            Err.Raise vbObjectError + 538, "ExcelInteractiveCanvas.BindingFormula", "テーブル名・名前を使うときは、ブックを渡してください(または ""シート名!A1:F13"" の形で): " & Address
        End If
        Set Target = FindTableOrNamedRange(SourceWorkbook, Address)
        If Target Is Nothing Then
            Err.Raise vbObjectError + 539, "ExcelInteractiveCanvas.BindingFormula", "データ連携のテーブル・名前が見つかりません: " & Address
        End If
    End If

    BindingFormula = QuoteSheetName(Target.Worksheet.Name) & "!" & Target.Address
End Function

'***************************************************************************************************
'* 機能　　：ブックの中から、テーブル(見出しを含む全体)か、名前の範囲を探します。無ければ Nothing
'***************************************************************************************************
Private Function FindTableOrNamedRange(SourceWorkbook As Object, ByVal TableOrName As String) As Object
    Dim Sheet As Object, Table As Object
    For Each Sheet In SourceWorkbook.Worksheets
        For Each Table In Sheet.ListObjects
            If StrComp(Table.Name, TableOrName, vbTextCompare) = 0 Then
                Set FindTableOrNamedRange = Table.Range
                Exit Function
            End If
        Next
    Next

    On Error Resume Next
    Set FindTableOrNamedRange = SourceWorkbook.Names(TableOrName).RefersToRange
    On Error GoTo 0
End Function

'***************************************************************************************************
'* 機能　　：シート名を ' で囲みます(中の ' は '' にします)
'***************************************************************************************************
Private Function QuoteSheetName(ByVal SheetName As String) As String
    QuoteSheetName = "'" & Replace(SheetName, "'", "''") & "'"
End Function

'***************************************************************************************************
'* 機能　　：雛形(目印を置き換えたもの)を部品に分け、無圧縮の zip のバイト列にします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・<pkg:part pkg:name="/..." pkg:contentType="..."><pkg:xmlData>…</pkg:xmlData></pkg:part> を 1 つずつ取り出します
'            ・[Content_Types].xml は、各部品の pkg:contentType から作って、先頭に入れます
'            ・zip の形：[見出し 30 バイト + 名前 + 中身] × 部品の数 → [目次 46 バイト + 名前] × 部品の数 → [終わり 22 バイト]
'***************************************************************************************************
Private Function BuildZip(ByVal Xml As String) As Byte()
    Dim Converter As CharacterCodeConversion: Set Converter = New CharacterCodeConversion

    '部品を取り出す(0 番目は [Content_Types].xml の場所として空けておく)
    Dim Names() As String, Bodies() As String
    ReDim Names(0 To 0): ReDim Bodies(0 To 0)
    Dim Overrides As String
    Dim Count As Long: Count = 1
    Dim Position As Long: Position = InStr(1, Xml, PartStart, vbBinaryCompare)
    Do While Position > 0
        Dim PartName As String: PartName = AttributeValue(Xml, Position, PartNameAttr)
        Dim PartType As String: PartType = AttributeValue(Xml, Position, PartTypeAttr)
        Dim DataStart As Long: DataStart = InStr(Position, Xml, XmlDataStart, vbBinaryCompare)
        Dim DataEnd As Long: DataEnd = InStr(DataStart + 1, Xml, XmlDataEnd, vbBinaryCompare)
        If DataStart = 0 Or DataEnd = 0 Then
            Err.Raise vbObjectError + 526, "ExcelInteractiveCanvas.BuildZip", "雛形の部品 " & PartName & " に <pkg:xmlData> がありません"
        End If

        ReDim Preserve Names(0 To Count): ReDim Preserve Bodies(0 To Count)
        Names(Count) = Mid$(PartName, 2)
        Bodies(Count) = XmlDeclaration & Mid$(Xml, DataStart + Len(XmlDataStart), DataEnd - DataStart - Len(XmlDataStart))
        If PartType <> RelsContentType And PartType <> XmlContentType Then
            Overrides = Overrides & "<Override PartName=""" & PartName & """ ContentType=""" & PartType & """/>"
        End If
        Count = Count + 1

        Position = InStr(DataEnd, Xml, PartStart, vbBinaryCompare)
    Loop
    If Count = 1 Then Err.Raise vbObjectError + 527, "ExcelInteractiveCanvas.BuildZip", "雛形に部品がありません"

    Names(0) = "[Content_Types].xml"
    Bodies(0) = XmlDeclaration & "<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">" & _
                "<Default Extension=""rels"" ContentType=""" & RelsContentType & """/>" & _
                "<Default Extension=""xml"" ContentType=""" & XmlContentType & """/>" & Overrides & "</Types>"

    '部品を UTF-8 のバイト列にして、全体の大きさを求める
    Dim NameBytes() As Variant, BodyBytes() As Variant, Crcs() As Long
    ReDim NameBytes(0 To Count - 1): ReDim BodyBytes(0 To Count - 1): ReDim Crcs(0 To Count - 1)
    Dim Total As Long
    Dim i As Long
    For i = 0 To Count - 1
        NameBytes(i) = Converter.BytesFromString(Names(i))
        BodyBytes(i) = Converter.BytesFromString(Bodies(i))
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
'* 機能　　：バイト配列の長さを返します(部品はどれも XML 宣言から始まるので、空にはなりません)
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
'* 機能　　：Position から始まる要素の、属性 Attr(name=" まで含めて渡す)の値を返します
'***************************************************************************************************
Private Function AttributeValue(ByVal Xml As String, ByVal Position As Long, ByVal Attr As String) As String
    Dim TagEnd As Long: TagEnd = InStr(Position, Xml, ">", vbBinaryCompare)
    Dim ValueStart As Long: ValueStart = InStr(Position, Xml, Attr, vbBinaryCompare)
    If ValueStart = 0 Or ValueStart > TagEnd Then
        Err.Raise vbObjectError + 528, "ExcelInteractiveCanvas.AttributeValue", "雛形の部品に " & Attr & " がありません"
    End If
    ValueStart = ValueStart + Len(Attr)
    AttributeValue = Mid$(Xml, ValueStart, InStr(ValueStart, Xml, """", vbBinaryCompare) - ValueStart)
End Function

'***************************************************************************************************
'* 機能　　：キャンバスの名前が、シート名として使えるかを確かめます(使えなければエラー)
'***************************************************************************************************
Private Sub CheckCanvasName(ByVal CanvasName As String)
    If LenB(CanvasName) = 0 Or Len(CanvasName) > MaxCanvasNameLen Then
        Err.Raise vbObjectError + 529, "ExcelInteractiveCanvas.CheckCanvasName", "キャンバスの名前は 1～" & MaxCanvasNameLen & " 文字にしてください: " & CanvasName
    End If

    Dim Ch As Variant
    For Each Ch In Array(":", "\", "/", "?", "*", "[", "]")
        If InStr(1, CanvasName, Ch, vbBinaryCompare) > 0 Then
            Err.Raise vbObjectError + 530, "ExcelInteractiveCanvas.CheckCanvasName", "キャンバスの名前に " & Ch & " は使えません: " & CanvasName
        End If
    Next
    If Left$(CanvasName, 1) = "'" Or Right$(CanvasName, 1) = "'" Then
        Err.Raise vbObjectError + 531, "ExcelInteractiveCanvas.CheckCanvasName", "キャンバスの名前の最初と最後に ' は使えません: " & CanvasName
    End If
End Sub

'***************************************************************************************************
'* 機能　　：文字列を XML のテキスト・属性値に入れられる形にします
'---------------------------------------------------------------------------------------------------
'* 機能説明：・改行(CR)とタブも文字参照にして、そのまま残るようにします
'            ・XML に入れられない制御文字(タブ・改行以外の 0x00～0x1F)は、取り除きます
'***************************************************************************************************
Private Function XmlEscape(ByVal Text As String) As String
    Dim Result As String: Result = Text
    Result = Replace(Result, "&", "&amp;")
    Result = Replace(Result, "<", "&lt;")
    Result = Replace(Result, ">", "&gt;")
    Result = Replace(Result, """", "&quot;")
    Result = Replace(Result, vbCr, "&#xD;")
    Result = Replace(Result, vbTab, "&#x9;")

    Dim Code As Long
    For Code = 0 To 31
        If Code <> 10 Then
            If InStr(1, Result, ChrW$(Code), vbBinaryCompare) > 0 Then Result = Replace(Result, ChrW$(Code), vbNullString)
        End If
    Next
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
        Err.Raise vbObjectError + 515, "ExcelInteractiveCanvas", "ファイルがありません: " & FullPath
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
End Sub
