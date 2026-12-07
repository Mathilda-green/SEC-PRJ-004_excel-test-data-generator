Attribute VB_Name = "modGenerator"
Option Explicit

'===============================================================================
' モジュール名: modGenerator
' 概要        : main シートからの設定・項目定義読込、配列上での高速データ生成、
'               重複禁止・NULL率制御、Excel数式型のNULL伝播評価、data転記を行う。
'===============================================================================

' main シートの上部設定を読み込む
Public Function ReadMainConfig() As tAppConfig
    Dim ws As Worksheet
    Dim cfg As tAppConfig

    Set ws = ThisWorkbook.Worksheets(SHEET_MAIN)
    cfg.RecordCountStr = Trim$(CStr(ws.Range(CELL_RECORD_COUNT).Value))
    cfg.FileName = Trim$(CStr(ws.Range(CELL_FILE_NAME).Value))
    cfg.AddTimestamp = Trim$(CStr(ws.Range(CELL_ADD_TIMESTAMP).Value))
    cfg.Extension = Trim$(CStr(ws.Range(CELL_EXTENSION).Value))
    cfg.HasHeader = Trim$(CStr(ws.Range(CELL_HAS_HEADER).Value))
    cfg.DelimiterType = Trim$(CStr(ws.Range(CELL_DELIMITER_TYPE).Value))
    cfg.CustomDelimiter = CStr(ws.Range(CELL_CUSTOM_DELIMITER).Value)
    cfg.Encoding = Trim$(CStr(ws.Range(CELL_ENCODING).Value))
    cfg.NewlineCode = Trim$(CStr(ws.Range(CELL_NEWLINE).Value))
    cfg.OutputFolder = Trim$(CStr(ws.Range(CELL_OUTPUT_FOLDER).Value))

    ReadMainConfig = cfg
End Function

' main シートの項目定義テーブル (12～211行のうちC列またはD列に入力がある最終行まで) を読み込む
Public Function ReadAllColumnDefs(ByRef outCols() As tColumnDef) As Long
    Dim ws As Worksheet
    Dim r As Long
    Dim lastRow As Long
    Dim rawArr As Variant
    Dim cnt As Long
    Dim col As tColumnDef
    Dim nameVal As String
    Dim typeVal As String

    Set ws = ThisWorkbook.Worksheets(SHEET_MAIN)
    lastRow = 0
    For r = DEF_END_ROW To DEF_START_ROW Step -1
        nameVal = Trim$(CStr(ws.Cells(r, COL_NAME).Value))
        typeVal = Trim$(CStr(ws.Cells(r, COL_DATA_TYPE).Value))
        If Len(nameVal) > 0 Or Len(typeVal) > 0 Then
            lastRow = r
            Exit For
        End If
    Next r

    If lastRow < DEF_START_ROW Then
        ReadAllColumnDefs = 0
        Exit Function
    End If

    cnt = lastRow - DEF_START_ROW + 1
    ReDim outCols(1 To cnt)
    rawArr = modUtils.ReadRangeAs2DArray(ws.Range(ws.Cells(DEF_START_ROW, COL_ENABLED), ws.Cells(lastRow, COL_NOTE)))

    For r = 1 To cnt
        col.RowIndex = DEF_START_ROW + r - 1
        col.EnabledStr = Trim$(CStr(rawArr(r, COL_ENABLED - 1)))
        col.IsEnabled = (col.EnabledStr = MARK_CHECK)
        col.ColName = Trim$(CStr(rawArr(r, COL_NAME - 1)))
        col.DataType = Trim$(CStr(rawArr(r, COL_DATA_TYPE - 1)))
        col.LengthStr = Trim$(CStr(rawArr(r, COL_LENGTH - 1)))
        col.LengthVal = 0
        col.FormatStr = CStr(rawArr(r, COL_FORMAT - 1))
        col.MinVal = CStr(rawArr(r, COL_MIN_VAL - 1))
        col.MaxVal = CStr(rawArr(r, COL_MAX_VAL - 1))
        col.OptionsStr = CStr(rawArr(r, COL_OPTIONS - 1))
        col.RefValue = CStr(rawArr(r, COL_REF_VALUE - 1))
        col.UniqueStr = Trim$(CStr(rawArr(r, COL_UNIQUE - 1)))
        col.IsUnique = (col.UniqueStr = MARK_CHECK) And modDataTypeLogic.IsUniqueSupportedType(col.DataType)
        col.NullRateStr = Trim$(CStr(rawArr(r, COL_NULL_RATE - 1)))
        col.NullRate = 0#
        col.Note = CStr(rawArr(r, COL_NOTE - 1))
        Set col.ParsedOptions = Nothing
        col.OutputColIndex = 0
        outCols(r) = col
    Next r

    ReadAllColumnDefs = cnt
End Function

' 有効項目リストに Excel数式 型が含まれているか判定する
Public Function HasFormulaColumn(ByRef activeCols() As tColumnDef, ByVal activeCount As Long) As Boolean
    Dim i As Long
    For i = 1 To activeCount
        If activeCols(i).DataType = TYPE_FORMULA Then
            HasFormulaColumn = True
            Exit Function
        End If
    Next i
End Function

' テストデータを生成して data シートへ一括出力する
Public Function GenerateTestData(ByRef cfg As tAppConfig, ByRef activeCols() As tColumnDef, _
                                 ByVal activeCount As Long, ByVal typeDicts As Object, _
                                 ByRef formulaEvalOrder() As Long, ByVal formulaCount As Long, _
                                 ByRef outFormulaErrCount As Long, ByRef outErrMsg As String) As Boolean
    Dim recCount As Long
    Dim dataArr() As String
    Dim headers() As String
    Dim c As Long
    Dim r As Long
    Dim col As tColumnDef
    Dim uniqDict As Object
    Dim valStr As String
    Dim isNullRow As Boolean
    Dim retry As Long
    Dim generatedOk As Boolean
    Dim wsData As Worksheet

    Randomize
    recCount = cfg.RecordCount
    outFormulaErrCount = 0
    outErrMsg = ""

    ReDim headers(1 To activeCount)
    ReDim dataArr(1 To recCount, 1 To activeCount)

    ' フェーズ1: 非数式列をメモリ上の2次元配列で生成
    For c = 1 To activeCount
        col = activeCols(c)
        headers(c) = col.ColName

        If col.DataType <> TYPE_FORMULA Then
            Application.StatusBar = "データ生成中 (" & CStr(c) & "/" & CStr(activeCount) & "): " & col.ColName
            If col.IsUnique Then
                Set uniqDict = CreateObject("Scripting.Dictionary")
            Else
                Set uniqDict = Nothing
            End If

            For r = 1 To recCount
                isNullRow = False
                If col.NullRate > 0# Then
                    If (modUtils.RandDouble01() * 100#) < col.NullRate Then
                        isNullRow = True
                    End If
                End If

                If isNullRow Then
                    dataArr(r, c) = ""
                ElseIf col.IsUnique Then
                    generatedOk = False
                    For retry = 1 To UNIQUE_RETRY_LIMIT
                        valStr = modDataTypeLogic.GenerateSingleValue(col, r, typeDicts)
                        If Not uniqDict.Exists(valStr) Then
                            uniqDict.Add valStr, True
                            dataArr(r, c) = valStr
                            generatedOk = True
                            Exit For
                        End If
                    Next retry
                    If Not generatedOk Then
                        outErrMsg = "項目「" & col.ColName & "」で重複しない値を生成できませんでした（行番号：" & CStr(r) & "）。"
                        Exit Function
                    End If
                Else
                    dataArr(r, c) = modDataTypeLogic.GenerateSingleValue(col, r, typeDicts)
                End If
            Next r
        End If
    Next c

    ' data シート初期化および一括転記 (全セル文字列書式 @)
    Application.StatusBar = "data シートへ書き込み中..."
    Set wsData = ThisWorkbook.Worksheets(SHEET_DATA)
    Call WriteToDataSheet(wsData, headers, dataArr, recCount, activeCount)

    ' フェーズ2: Excel数式列を依存順 (トポロジカルソート順) で評価・確定
    If formulaCount > 0 Then
        Call EvaluateFormulaColumns(wsData, activeCols, activeCount, dataArr, recCount, _
                                    formulaEvalOrder, formulaCount, outFormulaErrCount)
    End If

    GenerateTestData = True
End Function

' data シートをクリアして全セル @ 書式でヘッダとデータ本体を一括転記する
Private Sub WriteToDataSheet(ByVal wsData As Worksheet, ByRef headers() As String, _
                             ByRef dataArr() As String, ByVal recCount As Long, ByVal activeCount As Long)
    Dim totalRng As Range
    Dim headerArr() As String
    Dim c As Long

    wsData.Cells.Clear

    Set totalRng = wsData.Range(wsData.Cells(1, 1), wsData.Cells(recCount + 1, activeCount))
    totalRng.NumberFormatLocal = "@"

    ReDim headerArr(1 To 1, 1 To activeCount)
    For c = 1 To activeCount
        headerArr(1, c) = headers(c)
    Next c

    wsData.Range(wsData.Cells(1, 1), wsData.Cells(1, activeCount)).Value = headerArr
    wsData.Range(wsData.Cells(2, 1), wsData.Cells(recCount + 1, activeCount)).Value = dataArr
End Sub

' Excel数式列を依存順に1列ずつ評価し、NULL伝播制御の上で文字列値へ確定する
Private Sub EvaluateFormulaColumns(ByVal wsData As Worksheet, ByRef activeCols() As tColumnDef, _
                                   ByVal activeCount As Long, ByRef dataArr() As String, _
                                   ByVal recCount As Long, ByRef formulaEvalOrder() As Long, _
                                   ByVal formulaCount As Long, ByRef outFormulaErrCount As Long)
    Dim nameToIdx As Object
    Dim i As Long
    Dim ordIdx As Long
    Dim targetColIdx As Long
    Dim col As tColumnDef
    Dim phList As Collection
    Dim syntaxErr As String
    Dim refIndices() As Long
    Dim refLetters() As String
    Dim refNames() As String
    Dim refCnt As Long
    Dim ph As Variant
    Dim nullCalc As Boolean
    Dim calcRow() As Boolean
    Dim formulaArr() As Variant
    Dim resultArr() As String
    Dim hasCalcTarget As Boolean
    Dim r As Long
    Dim k As Long
    Dim isSelfNull As Boolean
    Dim hasRefNull As Boolean
    Dim expr As String
    Dim targetRng As Range
    Dim valArr As Variant
    Dim v As Variant
    Dim cellStr As String

    Set nameToIdx = CreateObject("Scripting.Dictionary")
    For i = 1 To activeCount
        If Not nameToIdx.Exists(activeCols(i).ColName) Then
            nameToIdx.Add activeCols(i).ColName, i
        End If
    Next i

    For ordIdx = 1 To formulaCount
        targetColIdx = formulaEvalOrder(ordIdx)
        col = activeCols(targetColIdx)
        Application.StatusBar = "Excel数式評価中 (" & CStr(ordIdx) & "/" & CStr(formulaCount) & "): " & col.ColName

        nullCalc = (LCase$(modDataTypeLogic.GetOptionString(col.ParsedOptions, "null_calc", "false")) = "true")
        Set phList = modValidator.ExtractFormulaPlaceholders(col.RefValue, syntaxErr)
        refCnt = phList.Count
        If refCnt > 0 Then
            ReDim refIndices(1 To refCnt)
            ReDim refLetters(1 To refCnt)
            ReDim refNames(1 To refCnt)
            k = 0
            For Each ph In phList
                k = k + 1
                refNames(k) = CStr(ph)
                refIndices(k) = CLng(nameToIdx(refNames(k)))
                refLetters(k) = modUtils.ColNumToLetter(refIndices(k))
            Next ph
        End If

        ReDim calcRow(1 To recCount)
        ReDim formulaArr(1 To recCount, 1 To 1)
        ReDim resultArr(1 To recCount, 1 To 1)
        hasCalcTarget = False

        For r = 1 To recCount
            isSelfNull = False
            If col.NullRate > 0# Then
                If (modUtils.RandDouble01() * 100#) < col.NullRate Then
                    isSelfNull = True
                End If
            End If

            hasRefNull = False
            If Not isSelfNull And Not nullCalc And refCnt > 0 Then
                For k = 1 To refCnt
                    If Len(dataArr(r, refIndices(k))) = 0 Then
                        hasRefNull = True
                        Exit For
                    End If
                Next k
            End If

            If isSelfNull Or hasRefNull Then
                calcRow(r) = False
                formulaArr(r, 1) = Empty
                resultArr(r, 1) = ""
                dataArr(r, targetColIdx) = ""
            Else
                calcRow(r) = True
                hasCalcTarget = True
                expr = col.RefValue
                For k = 1 To refCnt
                    expr = Replace(expr, "{" & refNames(k) & "}", refLetters(k) & CStr(r + 1))
                Next k
                formulaArr(r, 1) = expr
            End If
        Next r

        If hasCalcTarget Then
            Set targetRng = wsData.Range(wsData.Cells(2, targetColIdx), wsData.Cells(recCount + 1, targetColIdx))
            ' String() 配列ではなく Variant() 配列を割り当て、General 書式で数式として評価させる
            targetRng.ClearContents
            targetRng.NumberFormat = "General"
            targetRng.Formula = formulaArr
            targetRng.Dirty
            targetRng.Calculate

            valArr = modUtils.ReadRangeAs2DArray(targetRng)
            For r = 1 To recCount
                If calcRow(r) Then
                    v = valArr(r, 1)
                    If IsError(v) Then
                        outFormulaErrCount = outFormulaErrCount + 1
                        cellStr = modUtils.ErrorValueToString(v)
                    ElseIf IsEmpty(v) Then
                        cellStr = ""
                    ElseIf VarType(v) = vbBoolean Then
                        If CBool(v) Then cellStr = "TRUE" Else cellStr = "FALSE"
                    Else
                        cellStr = CStr(v)
                    End If
                Else
                    cellStr = ""
                End If
                resultArr(r, 1) = cellStr
                dataArr(r, targetColIdx) = cellStr
            Next r

            targetRng.NumberFormatLocal = "@"
            targetRng.Value = resultArr
        End If
    Next ordIdx
End Sub
