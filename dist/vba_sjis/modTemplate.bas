Attribute VB_Name = "modTemplate"
Option Explicit

'===============================================================================
' モジュール名: modTemplate
' 概要        : 定義テンプレート (.tdt) ファイルの保存および読込を行う。
'               [META] / [SETTINGS] / [COLUMNS] / [CUSTOM_TYPES] をサポートする。
'===============================================================================

' 値文字列内の特殊文字をエスケープする (\, Tab, CR, LF)
Public Function EscapeField(ByVal s As String) As String
    Dim res As String
    res = Replace(s, "\", "\\")
    res = Replace(res, vbTab, "\t")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    EscapeField = res
End Function

' 1パス状態機械走査でエスケープ済み文字列を厳密に復元する
Public Function UnescapeField(ByVal s As String) As String
    Dim res As String
    Dim i As Long
    Dim ch As String
    Dim nextCh As String
    Dim nLen As Long

    nLen = Len(s)
    If nLen = 0 Then Exit Function

    res = ""
    i = 1
    Do While i <= nLen
        ch = Mid$(s, i, 1)
        If ch = "\" And i < nLen Then
            nextCh = Mid$(s, i + 1, 1)
            Select Case nextCh
                Case "\": res = res & "\"
                Case "t": res = res & vbTab
                Case "r": res = res & vbCr
                Case "n": res = res & vbLf
                Case Else: res = res & ch & nextCh
            End Select
            i = i + 2
        Else
            res = res & ch
            i = i + 1
        End If
    Loop

    UnescapeField = res
End Function

' 現在の設定・定義一覧・参照中辞書を .tdt ファイルへ保存する
Public Sub SaveTemplateFile(ByVal filePath As String, ByRef cfg As tAppConfig, _
                            ByRef allCols() As tColumnDef, ByVal allCount As Long)
    Dim lines As Collection
    Dim i As Long
    Dim col As tColumnDef
    Dim rowFields(0 To 11) As String
    Dim refDicts As Object
    Dim dictName As String
    Dim dictKey As Variant
    Dim dictDesc As String
    Dim dictVals() As String
    Dim valCnt As Long
    Dim k As Long
    Dim outArr() As String
    Dim fullText As String

    Set lines = New Collection
    Set refDicts = CreateObject("Scripting.Dictionary")

    ' [META]
    lines.Add "[META]"
    lines.Add "tool_name=" & TDT_TOOL_NAME
    lines.Add "format_version=" & TDT_FORMAT_VERSION
    lines.Add "saved_at=" & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    lines.Add ""

    ' [SETTINGS]
    lines.Add "[SETTINGS]"
    lines.Add "record_count=" & EscapeField(cfg.RecordCountStr)
    lines.Add "file_name=" & EscapeField(cfg.FileName)
    lines.Add "add_timestamp=" & EscapeField(cfg.AddTimestamp)
    lines.Add "extension=" & EscapeField(cfg.Extension)
    lines.Add "delimiter_type=" & EscapeField(cfg.DelimiterType)
    lines.Add "custom_delimiter=" & EscapeField(cfg.CustomDelimiter)
    lines.Add "encoding=" & EscapeField(cfg.Encoding)
    lines.Add "newline=" & EscapeField(cfg.NewlineCode)
    lines.Add "has_header=" & EscapeField(cfg.HasHeader)
    lines.Add "output_folder=" & EscapeField(cfg.OutputFolder)
    lines.Add ""

    ' [COLUMNS]
    lines.Add "[COLUMNS]"
    lines.Add "enabled" & vbTab & "col_name" & vbTab & "data_type" & vbTab & "length" & vbTab & _
              "format" & vbTab & "min_val" & vbTab & "max_val" & vbTab & "options" & vbTab & _
              "ref_value" & vbTab & "unique" & vbTab & "null_rate" & vbTab & "note"

    For i = 1 To allCount
        col = allCols(i)
        rowFields(0) = EscapeField(col.EnabledStr)
        rowFields(1) = EscapeField(col.ColName)
        rowFields(2) = EscapeField(col.DataType)
        rowFields(3) = EscapeField(col.LengthStr)
        rowFields(4) = EscapeField(col.FormatStr)
        rowFields(5) = EscapeField(col.MinVal)
        rowFields(6) = EscapeField(col.MaxVal)
        rowFields(7) = EscapeField(col.OptionsStr)
        rowFields(8) = EscapeField(col.RefValue)
        rowFields(9) = EscapeField(col.UniqueStr)
        rowFields(10) = EscapeField(col.NullRateStr)
        rowFields(11) = EscapeField(col.Note)
        lines.Add Join(rowFields, vbTab)

        If col.DataType = TYPE_DICT_LIST Then
            dictName = Trim$(col.RefValue)
            If Len(dictName) > 0 Then
                If Not refDicts.Exists(dictName) Then
                    refDicts.Add dictName, True
                End If
            End If
        End If
    Next i
    lines.Add ""

    ' [CUSTOM_TYPES]
    lines.Add "[CUSTOM_TYPES]"
    For Each dictKey In refDicts.Keys
        dictName = CStr(dictKey)
        dictDesc = modTypeDict.GetDictionaryDesc(dictName)
        valCnt = modTypeDict.GetDictionaryValues(dictName, dictVals)
        lines.Add "[TYPE:" & EscapeField(dictName) & "]"
        lines.Add "desc=" & EscapeField(dictDesc)
        For k = 0 To valCnt - 1
            lines.Add EscapeField(dictVals(k))
        Next k
    Next dictKey

    ReDim outArr(1 To lines.Count)
    For i = 1 To lines.Count
        outArr(i) = CStr(lines(i))
    Next i
    fullText = Join(outArr, vbLf) & vbLf

    Call modUtils.WriteTextFileWithEncoding(filePath, fullText, "UTF-8(BOMなし)")
End Sub

' .tdt テンプレートファイルを読み込み、警告確認後に main と type を上書き反映する
Public Function LoadTemplateFile(ByVal filePath As String, ByRef wasCancelled As Boolean, _
                                 ByRef outMissingDicts As String, ByRef errMsg As String, _
                                 Optional ByVal silentConfirm As Boolean = False) As Boolean
    Dim rawText As String
    Dim allLines() As String
    Dim i As Long
    Dim lineStr As String
    Dim trimmed As String
    Dim curSection As String
    Dim metaDict As Object
    Dim settingsDict As Object
    Dim colHeaderLine As String
    Dim colDataLines As Collection
    Dim typeOrder As Collection
    Dim typeDescs As Object
    Dim typeValues As Object
    Dim curTypeName As String
    Dim eqPos As Long
    Dim kStr As String
    Dim vStr As String
    Dim ans As VbMsgBoxResult
    Dim dictNamesMsg As String
    Dim typeKey As Variant

    wasCancelled = False
    outMissingDicts = ""
    errMsg = ""

    rawText = modUtils.ReadUtf8TextFile(filePath)
    rawText = Replace(rawText, vbCrLf, vbLf)
    rawText = Replace(rawText, vbCr, vbLf)
    allLines = Split(rawText, vbLf)

    Set metaDict = CreateObject("Scripting.Dictionary")
    Set settingsDict = CreateObject("Scripting.Dictionary")
    Set colDataLines = New Collection
    Set typeOrder = New Collection
    Set typeDescs = CreateObject("Scripting.Dictionary")
    Set typeValues = CreateObject("Scripting.Dictionary")

    curSection = ""
    curTypeName = ""
    colHeaderLine = ""

    For i = LBound(allLines) To UBound(allLines)
        lineStr = allLines(i)
        trimmed = Trim$(lineStr)

        If trimmed = "[META]" Or trimmed = "[SETTINGS]" Or trimmed = "[COLUMNS]" Or trimmed = "[CUSTOM_TYPES]" Then
            curSection = trimmed
            curTypeName = ""
        ElseIf curSection = "[CUSTOM_TYPES]" And Left$(trimmed, 6) = "[TYPE:" And Right$(trimmed, 1) = "]" Then
            curTypeName = UnescapeField(Mid$(trimmed, 7, Len(trimmed) - 7))
            If Len(curTypeName) > 0 Then
                If Not typeValues.Exists(curTypeName) Then
                    typeOrder.Add curTypeName
                    typeDescs.Add curTypeName, ""
                    typeValues.Add curTypeName, New Collection
                End If
            End If
        ElseIf Len(trimmed) > 0 Then
            Select Case curSection
                Case "[META]"
                    eqPos = InStr(1, lineStr, "=", vbBinaryCompare)
                    If eqPos > 1 Then
                        kStr = Trim$(Left$(lineStr, eqPos - 1))
                        vStr = Trim$(Mid$(lineStr, eqPos + 1))
                        metaDict(kStr) = vStr
                    End If

                Case "[SETTINGS]"
                    eqPos = InStr(1, lineStr, "=", vbBinaryCompare)
                    If eqPos > 1 Then
                        kStr = Trim$(Left$(lineStr, eqPos - 1))
                        vStr = UnescapeField(Mid$(lineStr, eqPos + 1))
                        settingsDict(kStr) = vStr
                    End If

                Case "[COLUMNS]"
                    If Len(colHeaderLine) = 0 Then
                        colHeaderLine = lineStr
                    Else
                        colDataLines.Add lineStr
                    End If

                Case "[CUSTOM_TYPES]"
                    If Len(curTypeName) > 0 Then
                        If LCase$(Left$(lineStr, 5)) = "desc=" And Len(CStr(typeDescs(curTypeName))) = 0 _
                           And typeValues(curTypeName).Count = 0 Then
                            typeDescs(curTypeName) = UnescapeField(Mid$(lineStr, 6))
                        Else
                            typeValues(curTypeName).Add UnescapeField(lineStr)
                        End If
                    End If
            End Select
        End If
    Next i

    ' [META] 妥当性検証
    If Not metaDict.Exists("tool_name") Or Not metaDict.Exists("format_version") Then
        errMsg = "テンプレートファイルの [META] セクションが不正です。"
        Exit Function
    End If
    If CStr(metaDict("tool_name")) <> TDT_TOOL_NAME Then
        errMsg = "非対応のツール名です: " & CStr(metaDict("tool_name"))
        Exit Function
    End If
    If Left$(CStr(metaDict("format_version")), 2) <> "1." Then
        errMsg = "非対応のテンプレート形式バージョンです: " & CStr(metaDict("format_version"))
        Exit Function
    End If

    If Len(colHeaderLine) = 0 Then
        errMsg = "テンプレートファイルの [COLUMNS] ヘッダが見つかりません。"
        Exit Function
    End If

    If colDataLines.Count > MAX_COLUMNS Then
        errMsg = "項目定義行数が上限 (" & CStr(MAX_COLUMNS) & "行) を超えています。"
        Exit Function
    End If

    ' 上書き確認ダイアログ
    If Not silentConfirm Then
        If typeOrder.Count > 0 Then
            dictNamesMsg = JoinCollection(typeOrder, ", ")
            ans = MsgBox("テンプレートを読み込むと、現在の「main」シートの設定および同梱されている辞書（" & _
                         dictNamesMsg & "）の「type」シート内容が上書きされます。続行しますか？", _
                         vbYesNo + vbExclamation + vbDefaultButton2, "テンプレート読込確認")
        Else
            ans = MsgBox("テンプレートを読み込むと、現在の「main」シートの設定および項目定義一覧が上書きされます。続行しますか？", _
                         vbYesNo + vbExclamation + vbDefaultButton2, "テンプレート読込確認")
        End If
        If ans <> vbYes Then
            wasCancelled = True
            Exit Function
        End If
    End If

    ' 反映処理: [SETTINGS] -> [COLUMNS] -> [CUSTOM_TYPES]
    Call ApplySettingsToMain(settingsDict)
    Call ApplyColumnsToMain(colHeaderLine, colDataLines)

    For Each typeKey In typeOrder
        curTypeName = CStr(typeKey)
        Call ApplyCustomTypeToSheet(curTypeName, CStr(typeDescs(curTypeName)), typeValues(curTypeName))
    Next typeKey

    outMissingDicts = CollectMissingDictionariesAfterLoad()
    LoadTemplateFile = True
End Function

' [SETTINGS] の値を main 上部セルへ反映する
Private Sub ApplySettingsToMain(ByVal settingsDict As Object)
    Dim ws As Worksheet
    Dim recNum As Long
    Set ws = ThisWorkbook.Worksheets(SHEET_MAIN)

    If settingsDict.Exists("record_count") Then
        If modUtils.TryParseLong(CStr(settingsDict("record_count")), recNum) Then
            ws.Range(CELL_RECORD_COUNT).Value = recNum
        Else
            ws.Range(CELL_RECORD_COUNT).Value = settingsDict("record_count")
        End If
    End If
    If settingsDict.Exists("file_name") Then ws.Range(CELL_FILE_NAME).Value = settingsDict("file_name")
    If settingsDict.Exists("add_timestamp") Then ws.Range(CELL_ADD_TIMESTAMP).Value = settingsDict("add_timestamp")
    If settingsDict.Exists("extension") Then ws.Range(CELL_EXTENSION).Value = settingsDict("extension")
    If settingsDict.Exists("delimiter_type") Then ws.Range(CELL_DELIMITER_TYPE).Value = settingsDict("delimiter_type")
    If settingsDict.Exists("custom_delimiter") Then ws.Range(CELL_CUSTOM_DELIMITER).Value = settingsDict("custom_delimiter")
    If settingsDict.Exists("encoding") Then ws.Range(CELL_ENCODING).Value = settingsDict("encoding")
    If settingsDict.Exists("newline") Then ws.Range(CELL_NEWLINE).Value = settingsDict("newline")
    If settingsDict.Exists("has_header") Then ws.Range(CELL_HAS_HEADER).Value = settingsDict("has_header")
    If settingsDict.Exists("output_folder") Then ws.Range(CELL_OUTPUT_FOLDER).Value = settingsDict("output_folder")
End Sub

' [COLUMNS] をキー名マッピングで main 下部テーブルへ反映する
Private Sub ApplyColumnsToMain(ByVal headerLine As String, ByVal dataLines As Collection)
    Dim ws As Worksheet
    Dim headerKeys() As String
    Dim keyToSheetCol As Object
    Dim colMap() As Long
    Dim i As Long
    Dim r As Long
    Dim fields() As String
    Dim outArr() As String
    Dim targetCol As Long
    Dim rowCount As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_MAIN)
    ws.Range(ws.Cells(DEF_START_ROW, COL_ENABLED), ws.Cells(DEF_END_ROW, COL_NOTE)).ClearContents

    rowCount = dataLines.Count
    If rowCount = 0 Then Exit Sub

    Set keyToSheetCol = CreateObject("Scripting.Dictionary")
    keyToSheetCol.Add "enabled", COL_ENABLED - 1
    keyToSheetCol.Add "col_name", COL_NAME - 1
    keyToSheetCol.Add "data_type", COL_DATA_TYPE - 1
    keyToSheetCol.Add "length", COL_LENGTH - 1
    keyToSheetCol.Add "format", COL_FORMAT - 1
    keyToSheetCol.Add "min_val", COL_MIN_VAL - 1
    keyToSheetCol.Add "max_val", COL_MAX_VAL - 1
    keyToSheetCol.Add "options", COL_OPTIONS - 1
    keyToSheetCol.Add "ref_value", COL_REF_VALUE - 1
    keyToSheetCol.Add "unique", COL_UNIQUE - 1
    keyToSheetCol.Add "null_rate", COL_NULL_RATE - 1
    keyToSheetCol.Add "note", COL_NOTE - 1

    headerKeys = Split(headerLine, vbTab)
    ReDim colMap(LBound(headerKeys) To UBound(headerKeys))
    For i = LBound(headerKeys) To UBound(headerKeys)
        If keyToSheetCol.Exists(Trim$(headerKeys(i))) Then
            colMap(i) = CLng(keyToSheetCol(Trim$(headerKeys(i))))
        Else
            colMap(i) = 0
        End If
    Next i

    ReDim outArr(1 To rowCount, 1 To 12)
    For r = 1 To rowCount
        fields = Split(CStr(dataLines(r)), vbTab)
        For i = LBound(fields) To UBound(fields)
            If i <= UBound(colMap) Then
                targetCol = colMap(i)
                If targetCol >= 1 And targetCol <= 12 Then
                    outArr(r, targetCol) = UnescapeField(fields(i))
                End If
            End If
        Next i
    Next r

    ws.Range(ws.Cells(DEF_START_ROW, COL_ENABLED), ws.Cells(DEF_START_ROW + rowCount - 1, COL_NOTE)).Value = outArr
End Sub

' 同梱辞書を type シートへ反映する
Private Sub ApplyCustomTypeToSheet(ByVal dictName As String, ByVal desc As String, ByVal valCol As Collection)
    Dim vals() As String
    Dim i As Long
    Dim cnt As Long

    cnt = valCol.Count
    If cnt > 0 Then
        ReDim vals(0 To cnt - 1)
        For i = 1 To cnt
            vals(i - 1) = CStr(valCol(i))
        Next i
    End If

    Call modTypeDict.UpsertDictionary(dictName, desc, vals, cnt)
End Sub

' 読込後に main 内の辞書リスト参照先のうち type に未登録の辞書名一覧を取得する
Private Function CollectMissingDictionariesAfterLoad() As String
    Dim allCols() As tColumnDef
    Dim cnt As Long
    Dim typeDicts As Object
    Dim missing As Collection
    Dim seen As Object
    Dim i As Long
    Dim dName As String

    cnt = modGenerator.ReadAllColumnDefs(allCols)
    If cnt = 0 Then Exit Function

    Set typeDicts = modTypeDict.LoadAllDictionaries()
    Set missing = New Collection
    Set seen = CreateObject("Scripting.Dictionary")

    For i = 1 To cnt
        If allCols(i).DataType = TYPE_DICT_LIST Then
            dName = Trim$(allCols(i).RefValue)
            If Len(dName) > 0 Then
                If Not typeDicts.Exists(dName) And Not seen.Exists(dName) Then
                    seen.Add dName, True
                    missing.Add dName
                End If
            End If
        End If
    Next i

    If missing.Count > 0 Then
        CollectMissingDictionariesAfterLoad = JoinCollection(missing, ", ")
    End If
End Function

' Collection の全要素を指定区切りで結合する
Private Function JoinCollection(ByVal col As Collection, ByVal delim As String) As String
    Dim arr() As String
    Dim i As Long
    If col.Count = 0 Then Exit Function
    ReDim arr(1 To col.Count)
    For i = 1 To col.Count
        arr(i) = CStr(col(i))
    Next i
    JoinCollection = Join(arr, delim)
End Function
