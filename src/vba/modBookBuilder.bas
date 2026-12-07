Attribute VB_Name = "modBookBuilder"
Option Explicit

'===============================================================================
' モジュール名: modBookBuilder
' 概要        : main / type / data / 使い方 の4シート、入力規則、条件付き書式、
'               フォームコントロールボタン6個、標準辞書5種 (377件) を自動構築する。
'===============================================================================

' ツールブックの4シート構成・UI・標準辞書・クイックガイドを一括構築する
Public Sub BuildAllSheets()
    Dim wsMain As Worksheet
    Dim wsType As Worksheet
    Dim wsData As Worksheet
    Dim wsManual As Worksheet
    Dim prevScreen As Boolean
    Dim prevCalc As XlCalculation
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Set wsMain = EnsureWorksheet(SHEET_MAIN)
    Set wsType = EnsureWorksheet(SHEET_TYPE)
    Set wsData = EnsureWorksheet(SHEET_DATA)
    Set wsManual = EnsureWorksheet(SHEET_MANUAL)

    ' シート並び順を main -> type -> data -> 使い方 に統一し、余分な初期シートを整理
    Call CleanupExtraSheets
    wsMain.Move Before:=ThisWorkbook.Worksheets(1)
    wsType.Move After:=wsMain
    wsData.Move After:=wsType
    wsManual.Move After:=wsData

    ' J列入力規則が type!$1:$1 を参照するため type シートから先に構築する
    Call BuildTypeSheet(wsType)
    Call BuildMainSheet(wsMain)
    Call BuildDataSheet(wsData)
    Call BuildManualSheet(wsManual)

    wsMain.Activate
    wsMain.Range("B12").Select

    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Err.Raise Err.Number, Err.Source, "シート構築中にエラーが発生しました: " & Err.Description
End Sub

' 指定名のシートを取得する (存在しなければ末尾に作成)
Private Function EnsureWorksheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            Set EnsureWorksheet = ws
            Exit Function
        End If
    Next ws

    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = sheetName
    Set EnsureWorksheet = ws
End Function

' main / type / data / 使い方 以外の余分な空シートを削除する
Private Sub CleanupExtraSheets()
    Dim i As Long
    Dim nm As String
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        nm = ThisWorkbook.Worksheets(i).Name
        If StrComp(nm, SHEET_MAIN, vbTextCompare) <> 0 And _
           StrComp(nm, SHEET_TYPE, vbTextCompare) <> 0 And _
           StrComp(nm, SHEET_DATA, vbTextCompare) <> 0 And _
           StrComp(nm, SHEET_MANUAL, vbTextCompare) <> 0 Then
            If ThisWorkbook.Worksheets.Count > 4 Then
                ThisWorkbook.Worksheets(i).Delete
            End If
        End If
    Next i
End Sub

' type シートを構築し、標準5辞書 (計377件) を登録する
Private Sub BuildTypeSheet(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Cells.NumberFormatLocal = "@"
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10

    Call PopulateDictLastNames(ws, 1)
    Call PopulateDictFirstNames(ws, 2)
    Call PopulateDictPrefectures(ws, 3)
    Call PopulateDictCities(ws, 4)
    Call PopulateDictBuildings(ws, 5)

    With ws.Range("A1:O102").Borders
        .LineStyle = xlContinuous
        .Color = RGB(217, 217, 217)
    End With
    With ws.Range("A1:O1")
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(180, 198, 231)
    End With
    With ws.Range("A2:O2")
        .Interior.Color = RGB(242, 242, 242)
        .Font.Color = RGB(89, 89, 89)
    End With

    ws.Columns.ColumnWidth = 16
    ws.Activate
    ws.Range("A3").Select
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.FreezePanes = False
        ActiveWindow.SplitRow = 2
        ActiveWindow.SplitColumn = 0
        ActiveWindow.FreezePanes = True
    End If
    On Error GoTo 0
End Sub

' 指定列に辞書ヘッダ・説明・候補配列を書き込む
Private Sub WriteDictColumn(ByVal ws As Worksheet, ByVal colIdx As Long, _
                            ByVal dictName As String, ByVal desc As String, ByVal itemsStr As String)
    Dim arr() As String
    Dim outArr() As String
    Dim cnt As Long
    Dim i As Long

    ws.Columns(colIdx).NumberFormatLocal = "@"
    ws.Cells(1, colIdx).Value = dictName
    ws.Cells(2, colIdx).Value = desc

    arr = Split(itemsStr, "|")
    cnt = UBound(arr) - LBound(arr) + 1
    ReDim outArr(1 To cnt, 1 To 1)
    For i = 0 To cnt - 1
        outArr(i + 1, 1) = arr(LBound(arr) + i)
    Next i
    ws.Range(ws.Cells(3, colIdx), ws.Cells(2 + cnt, colIdx)).Value = outArr
End Sub

' A列: 姓 (100件)
Private Sub PopulateDictLastNames(ByVal ws As Worksheet, ByVal colIdx As Long)
    Dim s As String
    s = "佐藤|鈴木|高橋|田中|伊藤|渡辺|山本|中村|小林|加藤|吉田|山田|佐々木|山口|松本|井上|木村|林|斎藤|清水"
    s = s & "|山崎|森|池田|橋本|阿部|石川|山下|中島|石井|小川|前田|岡田|長谷川|藤田|後藤|近藤|村上|遠藤|青木|坂本"
    s = s & "|斉藤|福田|太田|西村|藤井|金子|岡本|藤原|三浦|中野|原田|小野|田村|竹内|金田|和田|中山|石田|上田|森田"
    s = s & "|原|柴田|酒井|工藤|横山|宮崎|宮本|内田|高木|安藤|島田|谷口|大野|高田|丸山|今井|河野|藤本|村田|武田"
    s = s & "|上野|杉山|増田|平野|大塚|千葉|久保|松井|小島|岩崎|木下|野口|松田|菊地|佐野|野村|新井|渡部|杉本|大西"
    Call WriteDictColumn(ws, colIdx, DICT_LAST_NAME, "氏名型用の標準苗字リスト", s)
End Sub

' B列: 名 (100件)
Private Sub PopulateDictFirstNames(ByVal ws As Worksheet, ByVal colIdx As Long)
    Dim s As String
    s = "陽翔|蓮|結衣|陽菜|太郎|花子|湊|蒼|葵|凛|樹|悠真|芽依|紬|大和|朝陽|咲良|莉子|翔太|拓海"
    s = s & "|美咲|さくら|健太|大輝|彩花|真央|直樹|和也|由美|恵子|颯太|悠人|美月|心春|陸|律|杏|琴音|海斗|翼"
    s = s & "|愛美|優衣|誠|亮|千尋|奈々|航|裕太|沙織|麻衣|暖|碧|陽葵|結菜|仁|新|詩|楓|健|修"
    s = s & "|理恵|智子|俊介|洋介|香織|由紀|達也|剛|久美子|直子|瑛太|彩葉|柚希|日向|晴|翔|七海|彩乃|雄太|康平"
    s = s & "|美穂|綾香|慎吾|光|優子|真由美|浩二|明|あかり|ほのか|慶|涼太|里奈|萌|隆|進|優花|春香|徹|洋子"
    Call WriteDictColumn(ws, colIdx, DICT_FIRST_NAME, "氏名型用の標準名前リスト", s)
End Sub

' C列: 住所_都道府県 (47件)
Private Sub PopulateDictPrefectures(ByVal ws As Worksheet, ByVal colIdx As Long)
    Dim s As String
    s = "北海道|青森県|岩手県|宮城県|秋田県|山形県|福島県|茨城県|栃木県|群馬県|埼玉県|千葉県|東京都|神奈川県|新潟県|富山県|石川県|福井県|山梨県|長野県"
    s = s & "|岐阜県|静岡県|愛知県|三重県|滋賀県|京都府|大阪府|兵庫県|奈良県|和歌山県|鳥取県|島根県|岡山県|広島県|山口県|徳島県|香川県|愛媛県|高知県|福岡県"
    s = s & "|佐賀県|長崎県|熊本県|大分県|宮崎県|鹿児島県|沖縄県"
    Call WriteDictColumn(ws, colIdx, DICT_PREF, "住所型用の47都道府県", s)
End Sub

' D列: 住所_市区町村 (100件)
Private Sub PopulateDictCities(ByVal ws As Worksheet, ByVal colIdx As Long)
    Dim s As String
    s = "中央区中央|中央区日本橋|港区赤坂|新宿区西新宿|渋谷区道玄坂|千代田区丸の内|品川区大崎|目黒区中目黒|世田谷区三軒茶屋|杉並区荻窪"
    s = s & "|豊島区東池袋|北区赤羽|板橋区成増|練馬区光が丘|足立区千住|葛飾区亀有|江戸川区小岩|八王子市旭町|立川市曙町|武蔵野市吉祥寺本町"
    s = s & "|西区みなとみらい|中区関内|港北区新横浜|川崎区駅前本町|中原区小杉町|大宮区桜木町|浦和区高砂|川口市栄町|船橋市本町|柏市柏"
    s = s & "|市川市八幡|松戸市松戸|美浜区海浜幕張|水戸市三の丸|宇都宮市馬場通り|前橋市大手町|高崎市八島町|札幌市中央区大通西|札幌市北区北八条西|函館市若松町"
    s = s & "|旭川市一条通|青森市長島|盛岡市大通|青葉区一番町|宮城野区榴岡|秋田市中通|山形市香澄町|郡山市駅前|新潟市中央区万代|富山市桜町"
    s = s & "|金沢市広坂|福井市大手|甲府市丸の内|長野市大字南長野|松本市中央|岐阜市橋本町|静岡市葵区追手町|浜松市中央区鍛冶町|名古屋市中村区名駅|名古屋市中区栄"
    s = s & "|津市羽所町|大津市打出浜|京都市下京区烏丸通|京都市中京区河原町|大阪市北区梅田|大阪市中央区難波|堺市堺区三国ヶ丘|神戸市中央区三宮町|姫路市駅前町|奈良市三条本町"
    s = s & "|和歌山市美園町|鳥取市東品治町|松江市朝日町|岡山市北区駅元町|広島市中区紙屋町|広島市南区松原町|山口市小郡下郷|徳島市一番町|高松市丸の内|松山市大街道"
    s = s & "|高知市帯屋町|福岡市博多区博多駅前|福岡市中央区天神|北九州市小倉北区浅野|久留米市東町|佐賀市駅前中央|長崎市尾上町|熊本市中央区手取本町|大分市府内町|宮崎市橘通東"
    s = s & "|鹿児島市中央町|那覇市久茂地|つくば市吾妻|所沢市日吉町|越谷市南越谷|町田市原町田|藤沢市南藤沢|相模原市中央区相模原|四日市市諏訪栄町|倉敷市阿知"
    Call WriteDictColumn(ws, colIdx, DICT_CITY, "住所型用のダミー市区町村", s)
End Sub

' E列: 建物名 (30件)
Private Sub PopulateDictBuildings(ByVal ws As Worksheet, ByVal colIdx As Long)
    Dim s As String
    s = "メゾンサンプル|テストハイツ|コーポダミー|サンライズタワー|グリーンヒルズ|パークサイドレジデンス|グランドメゾン中央|ロイヤルパレス駅前|クレストコート|ベルビューテラス"
    s = s & "|プレイス本町|コンフォートスクエア|リバーサイドヴィラ|アークヒルズ南|シティプラザ東|ヴィラージュ桜|エスポワール館|フォルテ新都心|ルミエールコート|ブライトンハイム"
    s = s & "|オアシスガーデン|スカイフロントビル|ハーモニーレジデンス|カームテラス|ソレイユ北|プリムローズハイツ|ノアーズアークビル|セントラルゲート|フローラルマンション|テラス大通"
    Call WriteDictColumn(ws, colIdx, DICT_BUILDING, "辞書リスト型用の架空マンション・ビル名", s)
End Sub

' main シートの全レイアウト・書式・入力規則・条件付き書式・ボタンを構築する
Private Sub BuildMainSheet(ByVal ws As Worksheet)
    Dim colWidths As Variant
    Dim i As Long
    Dim headers As Variant
    Dim r As Long
    Dim noVals() As Variant

    ws.Cells.UnMerge
    ws.Cells.Clear
    ws.Cells.FormatConditions.Delete
    Do While ws.Buttons.Count > 0
        ws.Buttons(1).Delete
    Loop

    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10

    ' A. 列幅設定 (A～M)
    colWidths = Array(4, 4, 16, 16, 4, 12, 12, 12, 28, 28, 8, 8, 24)
    For i = LBound(colWidths) To UBound(colWidths)
        ws.Columns(i + 1).ColumnWidth = CDbl(colWidths(i))
    Next i

    ' B. 上部エリア (1～9行目)
    ws.Range("A1").Value = "テストデータ自動生成ツール v1.1"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Color = RGB(31, 78, 120)

    ws.Range("C2").Value = "■ 生成・ファイル基本設定"
    ws.Range("F2").Value = "■ テキスト出力設定"
    ws.Range("I2").Value = "■ 出力先・操作"
    With ws.Range("C2,F2,I2")
        .Font.Bold = True
        .Font.Color = RGB(31, 78, 120)
    End With

    ' ラベルセル
    ws.Range("C3").Value = "データ生成件数"
    ws.Range("C4").Value = "ファイル名（拡張子除く）"
    ws.Range("C5").Value = "タイムスタンプ付与"
    ws.Range("C6").Value = "拡張子"
    ws.Range("C7").Value = "ヘッダ行出力"
    ws.Range("F3").Value = "区切り文字"
    ws.Range("F4").Value = "文字コード"
    ws.Range("F5").Value = "改行コード"
    ws.Range("F6").Value = "囲み文字"
    ws.Range("I3").Value = "出力先フォルダ（空欄＝ブックと同階層）"
    ws.Range("I3").ShrinkToFit = True

    With ws.Range("C3:C7,F3:F6,I3")
        .Interior.Color = RGB(242, 244, 248)
        .Font.Bold = True
    End With

    ' 入力セル書式・初期値
    ws.Range("D3").NumberFormatLocal = "#,##0"
    ws.Range("D3").Value = 100
    ws.Range("D4:D7").NumberFormatLocal = "@"
    ws.Range("D4").Value = "test_data"
    ws.Range("D5").Value = "なし"
    ws.Range("D6").Value = "csv"
    ws.Range("D7").Value = "あり"

    ws.Range("G3:H3,G4:G6,I4:L4").NumberFormatLocal = "@"
    ws.Range("G3").Value = "カンマ"
    ws.Range("H3").Value = ""
    ws.Range("G4").Value = "UTF-8(BOMなし)"
    ws.Range("G5").Value = "CRLF"
    ws.Range("G6").Value = QUOTE_FIXED_LABEL
    ws.Range("I4:L4").Merge
    ws.Range("I4").Value = ""

    ' 囲み文字固定表示の網掛け
    ws.Range("G6").Interior.Color = RGB(232, 232, 232)
    ws.Range("G6").Font.Color = RGB(100, 100, 100)

    ' 罫線
    With ws.Range("C3:D7,F3:G6,H3,I3,I4:L4")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
    End With

    ' 上部エリア入力規則
    Call AddListValidation(ws.Range("D5"), "なし,あり", True)
    Call AddListValidation(ws.Range("D6"), "csv,txt,xlsx,なし", True)
    Call AddListValidation(ws.Range("D7"), "あり,なし", True)
    Call AddListValidation(ws.Range("G3"), "カンマ,タブ,パイプ,スペース,任意", True)
    Call AddListValidation(ws.Range("G4"), "UTF-8(BOMなし),UTF-8(BOMあり),Shift-JIS", True)
    Call AddListValidation(ws.Range("G5"), "CRLF,LF", True)

    With ws.Range("D3").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="1", Formula2:=CStr(MAX_RECORD_COUNT)
        .IgnoreBlank = False
        .ShowError = True
        .ErrorTitle = "入力エラー"
        .ErrorMessage = "1～" & Format$(MAX_RECORD_COUNT, "#,##0") & " の整数を入力してください。"
    End With

    ' C. 下部エリア (10～211行目)
    ws.Range("A10").Value = "■ 項目定義一覧（有効＝○ の項目が左から順に出力されます）"
    ws.Range("A10").Font.Bold = True
    ws.Range("A10").Font.Color = RGB(31, 78, 120)

    headers = Array("No.", "有効", "項目名（ヘッダ）", "データ型", "桁数", "書式", _
                    "下限", "上限", "オプション", "辞書名 / 固定値 / 数式", _
                    "重複禁止", "NULL率(%)", "備考")
    For i = LBound(headers) To UBound(headers)
        ws.Cells(DEF_HEADER_ROW, i + 1).Value = CStr(headers(i))
    Next i

    With ws.Range("A11:M11")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(47, 85, 151)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Rows(DEF_HEADER_ROW).RowHeight = 24

    ' 明細行の表示形式・No.数式・罫線
    ws.Range("A12:A211,E12:E211,L12:L211").NumberFormatLocal = "0"
    ws.Range("B12:D211,F12:K211,M12:M211").NumberFormatLocal = "@"
    ws.Range("A12:A211").HorizontalAlignment = xlCenter
    ws.Range("B12:B211,K12:K211").HorizontalAlignment = xlCenter

    ReDim noVals(1 To MAX_COLUMNS, 1 To 1)
    For r = 1 To MAX_COLUMNS
        noVals(r, 1) = r
    Next r
    ws.Range("A12:A211").Value = noVals

    With ws.Range("A11:M211")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(217, 217, 217)
    End With

    ' 下部テーブル入力規則
    Call AddListValidation(ws.Range("B12:B211"), MARK_CHECK, True)
    Call AddListValidation(ws.Range("K12:K211"), MARK_CHECK, True)
    Call AddListValidation(ws.Range("D12:D211"), BuildDataTypeValidationList(), True)

    With ws.Range("E12:E211").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreaterEqual, Formula1:="1"
        .IgnoreBlank = True
        .ShowError = True
        .ErrorTitle = "入力エラー"
        .ErrorMessage = "1以上の整数を入力してください。"
    End With

    ' J列: 辞書ドロップダウン提示しつつ固定値・数式の手入力許可のためエラー表示OFF
    With ws.Range("J12:J211").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
             Operator:=xlBetween, Formula1:="=OFFSET(type!$A$1,0,0,1,MAX(1,COUNTA(type!$1:$1)))"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = False
    End With

    With ws.Range("L12:L211").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="0", Formula2:="100"
        .IgnoreBlank = True
        .ShowError = True
        .ErrorTitle = "入力エラー"
        .ErrorMessage = "0～100の整数を入力してください。"
    End With

    ' 条件付き書式を設定
    Call ApplyMainConditionalFormats(ws)

    ' フォームコントロールボタン6個を配置
    Call AddControlButton(ws, ws.Range("J3"), "参照...", "Btn_BrowseFolder", False)
    Call AddControlButton(ws, ws.Range("I6:I7"), "データ作成", "Btn_GenerateData", True)
    Call AddControlButton(ws, ws.Range("J6:J7"), "ファイル出力", "Btn_ExportFile", False)
    Call AddControlButton(ws, ws.Range("K5:L5"), "定義保存", "Btn_SaveTemplate", False)
    Call AddControlButton(ws, ws.Range("K6:L6"), "定義読込", "Btn_LoadTemplate", False)
    Call AddControlButton(ws, ws.Range("K7:L7"), "定義クリア", "Btn_ClearDefinitions", False)

    ' 目盛り線非表示・ウィンドウ枠固定 (A12)
    ws.Activate
    ws.Range("A12").Select
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayGridlines = False
        ActiveWindow.FreezePanes = False
        ActiveWindow.SplitRow = 11
        ActiveWindow.SplitColumn = 0
        ActiveWindow.FreezePanes = True
    End If
    On Error GoTo 0
End Sub

' リスト入力規則の共通設定ヘルパー
Private Sub AddListValidation(ByVal rng As Range, ByVal listFormula As String, ByVal showErr As Boolean)
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:=listFormula
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = showErr
    End With
End Sub

' 15データ型名のカンマ区切り文字列を返す
Private Function BuildDataTypeValidationList() As String
    Dim arr(0 To 14) As String
    arr(0) = TYPE_SEQUENCE
    arr(1) = TYPE_INTEGER
    arr(2) = TYPE_DECIMAL
    arr(3) = TYPE_BOOLEAN
    arr(4) = TYPE_DATE
    arr(5) = TYPE_TIME
    arr(6) = TYPE_RAND_STR
    arr(7) = TYPE_FIXED
    arr(8) = TYPE_FULL_NAME
    arr(9) = TYPE_ADDRESS
    arr(10) = TYPE_ZIP_CODE
    arr(11) = TYPE_EMAIL
    arr(12) = TYPE_PHONE
    arr(13) = TYPE_DICT_LIST
    arr(14) = TYPE_FORMULA
    BuildDataTypeValidationList = Join(arr, ",")
End Function

' main シートの条件付き書式 (上部2ルール・下部8ルール) を設定する
Private Sub ApplyMainConditionalFormats(ByVal ws As Worksheet)
    Dim fc As FormatCondition

    ' 3.1 上部エリア
    Set fc = ws.Range("G3:H3,G4:G6").FormatConditions.Add(Type:=xlExpression, Formula1:="=$D$6=""xlsx""")
    fc.Interior.Color = RGB(232, 232, 232)
    fc.Font.Color = RGB(136, 136, 136)

    Set fc = ws.Range("H3").FormatConditions.Add(Type:=xlExpression, Formula1:="=$G$3<>""任意""")
    fc.Interior.Color = RGB(232, 232, 232)
    fc.Font.Color = RGB(136, 136, 136)

    ' 3.2 下部エリア (優先1: 無効行識別 / 条件を満たす場合は停止ON)
    Set fc = ws.Range("A12:M211").FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=AND($B12<>""○"",OR($C12<>"""",$D12<>""""))")
    fc.Font.Color = RGB(160, 160, 160)
    fc.Font.Italic = True
    fc.StopIfTrue = True

    ' 優先2～8: 配列定数依存を避け FIND ベースで全Excelバージョン互換のグレーアウトを設定
    Call AddGrayoutRule(ws.Range("E12:E211"), "|連番|ランダム文字列|")
    Call AddGrayoutRule(ws.Range("F12:F211"), "|連番|整数|小数|日付|時刻|")
    Call AddGrayoutRule(ws.Range("G12:G211"), "|連番|整数|小数|日付|時刻|ランダム文字列|")
    Call AddGrayoutRule(ws.Range("H12:H211"), "|整数|小数|日付|時刻|ランダム文字列|")
    Call AddGrayoutRule(ws.Range("I12:I211"), "|連番|小数|真偽値|ランダム文字列|氏名|住所|郵便番号|メールアドレス|電話番号|Excel数式|")
    Call AddGrayoutRule(ws.Range("J12:J211"), "|固定値|辞書リスト|Excel数式|")
    Call AddGrayoutRule(ws.Range("K12:K211"), "|整数|小数|ランダム文字列|メールアドレス|電話番号|辞書リスト|")
End Sub

' D列のデータ型が pipeList に含まれない場合にグレー背景を適用する
Private Sub AddGrayoutRule(ByVal rng As Range, ByVal pipeList As String)
    Dim fc As FormatCondition
    Dim expr As String
    expr = "=AND($D12<>"""",ISERROR(FIND(""|""&$D12&""|"",""" & pipeList & """)))"
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:=expr)
    fc.Interior.Color = RGB(234, 234, 234)
    fc.StopIfTrue = False
End Sub

' フォームコントロールボタンをセル領域に合わせて配置する
Private Sub AddControlButton(ByVal ws As Worksheet, ByVal targetRng As Range, _
                             ByVal caption As String, ByVal macroName As String, ByVal isAccent As Boolean)
    Dim btn As Button
    Set btn = ws.Buttons.Add(targetRng.Left + 2, targetRng.Top + 1.5, _
                             targetRng.Width - 4, targetRng.Height - 3)
    btn.Caption = caption
    btn.OnAction = macroName
    btn.Placement = xlMove
    btn.Font.Name = "Meiryo UI"
    If isAccent Then
        btn.Font.Size = 11
        btn.Font.Bold = True
        btn.Font.Color = RGB(0, 82, 155)
    Else
        btn.Font.Size = 10
        btn.Font.Bold = False
    End If
End Sub

' data シートを初期化する
Private Sub BuildDataSheet(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Cells.NumberFormatLocal = "@"
End Sub

' 使い方シート (ブック内クイックガイド早見表) を構築する
Private Sub BuildManualSheet(ByVal ws As Worksheet)
    Dim colWidths As Variant
    Dim i As Long

    ws.Cells.UnMerge
    ws.Cells.Clear
    ws.Cells.NumberFormatLocal = "@"
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10

    colWidths = Array(4, 18, 22, 28, 34, 28)
    For i = LBound(colWidths) To UBound(colWidths)
        ws.Columns(i + 1).ColumnWidth = CDbl(colWidths(i))
    Next i

    ' ブロック1: タイトル帯 (B2:F2)
    ws.Range("B2:F2").Merge
    ws.Range("B2").Value = "テストデータ自動生成ツール v1.1 クイックガイド（使い方早見表）"
    With ws.Range("B2:F2")
        .Font.Size = 13
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 120)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    ws.Rows(2).RowHeight = 30

    ' ブロック2: 基本の3ステップ (4～8行目)
    ws.Range("B4").Value = "■ 基本の3ステップ"
    ws.Range("B4").Font.Bold = True
    ws.Range("B4").Font.Color = RGB(31, 78, 120)

    Call WriteManualStepRow(ws, 5, "Step 1", "定義を入力（または読込）", _
        "main シートの12行目以降に、有効＝○・項目名・データ型・条件を入力します。（[定義読込] から .tdt サンプルも利用可）")
    Call WriteManualStepRow(ws, 6, "Step 2", "[データ作成] を押す", _
        "data シートへ全件が文字列として一括生成されます。テスト用に一部のセルを data シート上で直接書き換えることも可能です。")
    Call WriteManualStepRow(ws, 7, "Step 3", "[ファイル出力] を押す", _
        "main シート上部の出力設定（CSV / TXT / XLSX / 文字コード）に従い、data シートの現在内容をファイル保存します。")
    Call WriteManualStepRow(ws, 8, "補足", "グレーアウトと詳細資料", _
        "データ型を選ぶと不要な列は自動でグレー色になります。図解付きの詳細手順やFAQは同梱の「操作マニュアル.html」をご覧ください。")

    ' ブロック3: 全15データ型・オプション早見表 (10～26行目)
    ws.Range("B10").Value = "■ 全15データ型・オプション早見表（オプションは I列に key=value;key=value で指定）"
    ws.Range("B10").Font.Bold = True
    ws.Range("B10").Font.Color = RGB(31, 78, 120)

    ws.Range("B11").Value = "No. / データ型"
    ws.Range("C11").Value = "主な必須・入力列"
    ws.Range("D11").Value = "オプション (I列 / 既定値)"
    ws.Range("E11").Value = "設定例 -> 出力例"
    ws.Range("F11").Value = "補足・注意点"
    With ws.Range("B11:F11")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(47, 85, 151)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(11).RowHeight = 24

    Call WriteManualTypeRow(ws, 12, "1. 連番", "桁数(E), 書式(F), 下限(G:既定1)", "step=1; prefix=; suffix=", "E=6, I=prefix=ORD-;step=1 -> ORD-000001", "重複禁止は自動で無視されます")
    Call WriteManualTypeRow(ws, 13, "2. 整数", "下限(G), 上限(H), 書式(F), 重複(K)", "(なし)", "G=100, H=9999, F=0000 -> 0452", "書式指定でゼロ埋め可")
    Call WriteManualTypeRow(ws, 14, "3. 小数", "下限(G), 上限(H), 書式(F), 重複(K)", "scale=2 (0～10)", "G=0, H=1, I=scale=3 -> 0.425", "F列優先、未指定時はscale桁固定")
    Call WriteManualTypeRow(ws, 15, "4. 真偽値", "オプション(I:任意)", "true=TRUE; false=FALSE", "I=true=1;false=0 -> 1 または 0", "50%の確率で2値を出力")
    Call WriteManualTypeRow(ws, 16, "5. 日付", "下限(G), 上限(H), 書式(F)", "(なし)", "G=2026/01/01, H=2026/12/31, F=YYYYMMDD -> 20260815", "G/Hは YYYY/MM/DD 形式必須")
    Call WriteManualTypeRow(ws, 17, "6. 時刻", "下限(G), 上限(H), 書式(F)", "(なし)", "G=09:00:00, H=18:00:00, F=HH:MM:SS -> 14:23:05", "G/Hは HH:MM:SS 形式必須")
    Call WriteManualTypeRow(ws, 18, "7. ランダム文字列", "桁数(E) または 下限(G)+上限(H), 重複(K)", "chars=upper+lower+num (他 hira, hkana)", "E=8, I=chars=upper+num -> A7K9P2M1", "E空欄時はG～H文字の可変長")
    Call WriteManualTypeRow(ws, 19, "8. 固定値", "J列(固定値)", "(なし)", "J=TEST_V1 -> TEST_V1", "全行に同一文字列を出力")
    Call WriteManualTypeRow(ws, 20, "9. 氏名", "オプション(I:任意)", "sep=full (full=全角 / half=半角 / none=なし)", "I=sep=half -> 佐藤 結衣", "type シートの 姓・名 を参照")
    Call WriteManualTypeRow(ws, 21, "10. 住所", "オプション(I:任意)", "street=true (true / false)", "I=street=true -> 東京都港区赤坂1-2-3", "type シートの都道府県・市区町村を参照")
    Call WriteManualTypeRow(ws, 22, "11. 郵便番号", "オプション(I:任意)", "hyphen=true (true / false)", "I=hyphen=false -> 2610004", "000-0000～999-9999 を生成")
    Call WriteManualTypeRow(ws, 23, "12. メールアドレス", "オプション(I:任意), 重複(K)", "prefix=user; domain=example.com", "I=prefix=qa;domain=example.jp -> qa_a8f2k9p1@example.jp", "実在誤送信防止のため予約ドメイン推奨")
    Call WriteManualTypeRow(ws, 24, "13. 電話番号", "オプション(I:任意), 重複(K)", "type=mobile (mobile / fixed); hyphen=true", "I=type=fixed;hyphen=true -> 03-0000-4821", "架空番号帯 090/03-0000-xxxx を生成")
    Call WriteManualTypeRow(ws, 25, "14. 辞書リスト", "J列(辞書名), 重複(K)", "(なし)", "J=建物名 -> メゾンサンプル", "type シートに独自列を追加して利用可")
    Call WriteManualTypeRow(ws, 26, "15. Excel数式", "J列({項目名} 含む数式)", "null_calc=false (true / false)", "J=={単価}*{数量} -> 単価*数量の結果", "既定は参照先NULL時に空文字(NULL伝播)")

    With ws.Range("B11:F26")
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
    End With

    ' ブロック4: よくあるポイント・注意点 (28～33行目)
    ws.Range("B28").Value = "■ 実務でつまずきやすいポイント"
    ws.Range("B28").Font.Bold = True
    ws.Range("B28").Font.Color = RGB(31, 78, 120)

    Call WriteManualStepRow(ws, 29, "NULL時の数式", "既定はNULL伝播、強制計算は null_calc=true", _
        "参照先がNULL率で空欄になると既定では空欄を返します。IF関数等で計算したい場合は I列に null_calc=true を指定してください。")
    Call WriteManualStepRow(ws, 30, "OneDrive連携時", "出力先フォルダ (I4) にローカルパスを指定", _
        "ブックをOneDrive上で開くと空欄時の出力先がWeb URLになりエラーになります。[参照...] ボタンからローカルフォルダを指定してください。")
    Call WriteManualStepRow(ws, 31, "独自辞書の追加", "type シートの右側の空き列へ左詰めで追加", _
        "1行目に辞書名、2行目に説明、3行目以降に候補値を入力すると main シート J列のリストに即座に表示されます。")
    Call WriteManualStepRow(ws, 32, "重複禁止×NULL", "NULL率0%かつ候補数不足は実行前エラー", _
        "辞書リスト等で重複禁止を使う場合、候補数が生成件数以上になるようにしてください（NULLは重複判定から除外されます）。")
    Call WriteManualStepRow(ws, 33, "テンプレート共有", "[定義保存] / [定義読込] (.tdt形式)", _
        "参照中の辞書データも .tdt に同梱されます。読込時は現在の main と該当辞書が上書きされるため確認ダイアログが出ます。")

    ws.Activate
    ws.Range("B2").Select
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayGridlines = False
    End If
    On Error GoTo 0
End Sub

' 使い方シートのステップ/注意点1行を出力する
Private Sub WriteManualStepRow(ByVal ws As Worksheet, ByVal rowIdx As Long, _
                               ByVal tagText As String, ByVal titleText As String, ByVal descText As String)
    ws.Cells(rowIdx, 2).Value = tagText
    ws.Cells(rowIdx, 2).Font.Bold = True
    ws.Cells(rowIdx, 2).Interior.Color = RGB(242, 244, 248)
    ws.Cells(rowIdx, 2).HorizontalAlignment = xlCenter
    ws.Cells(rowIdx, 2).VerticalAlignment = xlCenter

    ws.Cells(rowIdx, 3).Value = titleText
    ws.Cells(rowIdx, 3).Font.Bold = True
    ws.Cells(rowIdx, 3).VerticalAlignment = xlCenter
    ws.Cells(rowIdx, 3).WrapText = True

    ws.Range(ws.Cells(rowIdx, 4), ws.Cells(rowIdx, 6)).Merge
    ws.Cells(rowIdx, 4).Value = descText
    ws.Cells(rowIdx, 4).WrapText = True
    ws.Cells(rowIdx, 4).VerticalAlignment = xlCenter

    With ws.Range(ws.Cells(rowIdx, 2), ws.Cells(rowIdx, 6)).Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With
    ws.Rows(rowIdx).RowHeight = 32
End Sub

' 使い方シートの15データ型早見表1行を出力する
Private Sub WriteManualTypeRow(ByVal ws As Worksheet, ByVal rowIdx As Long, _
                               ByVal typeLabel As String, ByVal colsText As String, _
                               ByVal optText As String, ByVal exampleText As String, ByVal noteText As String)
    ws.Cells(rowIdx, 2).Value = typeLabel
    ws.Cells(rowIdx, 2).Font.Bold = True
    ws.Cells(rowIdx, 3).Value = colsText
    ws.Cells(rowIdx, 4).Value = optText
    ws.Cells(rowIdx, 5).Value = exampleText
    ws.Cells(rowIdx, 6).Value = noteText

    With ws.Range(ws.Cells(rowIdx, 2), ws.Cells(rowIdx, 6))
        .WrapText = True
        .VerticalAlignment = xlCenter
    End With
    If rowIdx Mod 2 = 1 Then
        ws.Range(ws.Cells(rowIdx, 2), ws.Cells(rowIdx, 6)).Interior.Color = RGB(249, 250, 252)
    End If
    ws.Rows(rowIdx).RowHeight = 28
End Sub
