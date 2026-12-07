Attribute VB_Name = "modValidator"
Option Explicit

'===============================================================================
' モジュール名: modValidator
' 概要        : main シートの上部設定および項目定義テーブルの事前検証、
'               重複成立性チェック、Excel数式型の参照先・循環参照検証を行う。
'===============================================================================

' データ生成時の基本設定 (生成件数) を検証する
Public Function ValidateConfigForGenerate(ByRef cfg As tAppConfig, ByRef errors As Collection) As Boolean
    Dim cnt As Long
    Dim ok As Boolean

    ok = True
    If Not modUtils.TryParseLong(cfg.RecordCountStr, cnt) Then
        errors.Add "データ生成件数 (D3) は 1～" & Format$(MAX_RECORD_COUNT, "#,##0") & " の整数で入力してください。"
        ok = False
    ElseIf cnt < 1 Or cnt > MAX_RECORD_COUNT Then
        errors.Add "データ生成件数 (D3) は 1～" & Format$(MAX_RECORD_COUNT, "#,##0") & " の範囲で指定してください。"
        ok = False
    Else
        cfg.RecordCount = cnt
    End If

    ValidateConfigForGenerate = ok
End Function

' ファイル出力時の設定と出力先フォルダの書き込み可否を検証する
Public Function ValidateConfigForExport(ByRef cfg As tAppConfig, ByRef resolvedFolder As String, ByRef errors As Collection) As Boolean
    Dim ok As Boolean
    Dim errMsg As String

    ok = True
    If Not modUtils.IsValidFileName(cfg.FileName, errMsg) Then
        errors.Add "ファイル名 (D4): " & errMsg
        ok = False
    End If

    If cfg.AddTimestamp <> "なし" And cfg.AddTimestamp <> "あり" Then
        errors.Add "タイムスタンプ付与 (D5) は「なし」または「あり」を選択してください。"
        ok = False
    End If

    Select Case cfg.Extension
        Case "csv", "txt", "xlsx", "なし"
        Case Else
            errors.Add "拡張子 (D6) は csv / txt / xlsx / なし のいずれかを選択してください。"
            ok = False
    End Select

    If cfg.HasHeader <> "あり" And cfg.HasHeader <> "なし" Then
        errors.Add "ヘッダ行出力 (D7) は「あり」または「なし」を選択してください。"
        ok = False
    End If

    If cfg.Extension <> "xlsx" Then
        Select Case cfg.DelimiterType
            Case "カンマ", "タブ", "パイプ", "スペース"
            Case "任意"
                If Len(cfg.CustomDelimiter) <> 1 Then
                    errors.Add "区切り文字で「任意」を選択した場合、H3 に1文字の区切り文字を入力してください。"
                    ok = False
                End If
            Case Else
                errors.Add "区切り文字 (G3) が不正です。"
                ok = False
        End Select

        Select Case cfg.Encoding
            Case "UTF-8(BOMなし)", "UTF-8(BOMあり)", "Shift-JIS"
            Case Else
                errors.Add "文字コード (G4) が不正です。"
                ok = False
        End Select

        If cfg.NewlineCode <> "CRLF" And cfg.NewlineCode <> "LF" Then
            errors.Add "改行コード (G5) は「CRLF」または「LF」を選択してください。"
            ok = False
        End If
    End If

    resolvedFolder = modUtils.ResolveOutputFolder(cfg.OutputFolder, errMsg)
    If Len(resolvedFolder) = 0 Then
        errors.Add errMsg
        ok = False
    ElseIf Not modUtils.EnsureFolderWritable(resolvedFolder, errMsg) Then
        errors.Add errMsg
        ok = False
    End If

    ValidateConfigForExport = ok
End Function

' 項目定義テーブルを全件検証し、有効項目配列と数式評価順 (トポロジカルソート) を生成する
Public Function ValidateColumns(ByRef allCols() As tColumnDef, ByVal allCount As Long, _
                                ByVal typeDicts As Object, ByVal recordCount As Long, _
                                ByRef activeCols() As tColumnDef, ByRef activeCount As Long, _
                                ByRef formulaEvalOrder() As Long, ByRef formulaCount As Long, _
                                ByRef errors As Collection) As Boolean
    Dim i As Long
    Dim col As tColumnDef
    Dim nameToIdx As Object
    Dim dupNames As Object
    Dim rowLabel As String
    Dim optErr As String
    Dim parsedDict As Object

    activeCount = 0
    formulaCount = 0
    If allCount <= 0 Then
        errors.Add "項目定義一覧に定義が入力されていません。"
        Exit Function
    End If

    ReDim activeCols(1 To allCount)
    Set nameToIdx = CreateObject("Scripting.Dictionary")
    Set dupNames = CreateObject("Scripting.Dictionary")

    ' 第1パス: 有効行の抽出、個別項目の構文・パラメータ・辞書検証
    For i = 1 To allCount
        col = allCols(i)
        If col.IsEnabled Then
            activeCount = activeCount + 1
            col.OutputColIndex = activeCount
            rowLabel = CStr(col.RowIndex) & "行目"

            If Len(Trim$(col.ColName)) = 0 Then
                errors.Add rowLabel & ": 「項目名（ヘッダ）」が未入力です。"
            Else
                If nameToIdx.Exists(col.ColName) Then
                    dupNames(col.ColName) = True
                Else
                    nameToIdx.Add col.ColName, activeCount
                End If
            End If

            If Not modDataTypeLogic.IsSupportedDataType(col.DataType) Then
                errors.Add rowLabel & " (" & col.ColName & "): データ型「" & col.DataType & "」は未対応です。"
            Else
                ' オプション列のパース・検証
                If Not modDataTypeLogic.ParseOptions(col.OptionsStr, col.DataType, parsedDict, optErr) Then
                    errors.Add rowLabel & " (" & col.ColName & "): " & optErr
                End If
                Set col.ParsedOptions = parsedDict

                ' NULL率検証
                If Len(Trim$(col.NullRateStr)) = 0 Then
                    col.NullRate = 0#
                ElseIf Not modUtils.IsStrictInteger(col.NullRateStr) Then
                    errors.Add rowLabel & " (" & col.ColName & "): NULL率(%) は 0～100 の整数で指定してください。"
                Else
                    col.NullRate = CDbl(Trim$(col.NullRateStr))
                    If col.NullRate < 0# Or col.NullRate > 100# Then
                        errors.Add rowLabel & " (" & col.ColName & "): NULL率(%) は 0～100 の範囲で指定してください。"
                    End If
                End If

                ' 重複禁止列の妥当性確認
                If Len(Trim$(col.UniqueStr)) > 0 And Trim$(col.UniqueStr) <> MARK_CHECK Then
                    errors.Add rowLabel & " (" & col.ColName & "): 重複禁止列は「" & MARK_CHECK & "」または空欄にしてください。"
                End If

                ' 型別の必須列・範囲・辞書存在・重複成立性検証
                Call ValidateSingleColumnByType(col, typeDicts, recordCount, errors)
            End If

            activeCols(activeCount) = col
        End If
    Next i

    If activeCount = 0 Then
        errors.Add "有効（" & MARK_CHECK & "）に設定されている項目が1件もありません。"
        Exit Function
    End If

    ReDim Preserve activeCols(1 To activeCount)

    ' 第2パス: Excel数式型のプレースホルダ存在確認と循環参照検知 (Kahn法)
    Call ValidateFormulaDependencies(activeCols, activeCount, nameToIdx, dupNames, _
                                     formulaEvalOrder, formulaCount, errors)

    ValidateColumns = (errors.Count = 0)
End Function

' 単一項目のデータ型別パラメータおよび重複成立性を検証する
Private Sub ValidateSingleColumnByType(ByRef col As tColumnDef, ByVal typeDicts As Object, _
                                       ByVal recordCount As Long, ByRef errors As Collection)
    Dim label As String
    Dim dMin As Date
    Dim dMax As Date
    Dim sMin As Long
    Dim sMax As Long
    Dim nMin As Double
    Dim nMax As Double
    Dim lenVal As Long
    Dim minLen As Long
    Dim maxLen As Long
    Dim dictName As String
    Dim dictArr As Variant
    Dim dictCount As Long

    label = CStr(col.RowIndex) & "行目 (" & col.ColName & " / " & col.DataType & "): "

    Select Case col.DataType
        Case TYPE_SEQUENCE
            If Len(Trim$(col.LengthStr)) > 0 Then
                If Not modUtils.TryParseLong(col.LengthStr, lenVal) Then
                    errors.Add label & "桁数は1以上の整数で指定してください。"
                ElseIf lenVal < 1 Or lenVal > 10000 Then
                    errors.Add label & "桁数は1～10000の範囲で指定してください。"
                Else
                    col.LengthVal = lenVal
                End If
            End If
            If Len(Trim$(col.MinVal)) > 0 And Not modUtils.IsStrictInteger(col.MinVal) Then
                errors.Add label & "開始値は整数で指定してください。"
            End If

        Case TYPE_INTEGER
            If Not modUtils.IsStrictInteger(col.MinVal) Or Not modUtils.IsStrictInteger(col.MaxVal) Then
                errors.Add label & "最小値と最大値はどちらも整数で入力してください。"
            Else
                nMin = CDbl(Trim$(col.MinVal))
                nMax = CDbl(Trim$(col.MaxVal))
                If nMin > nMax Then
                    errors.Add label & "最小値は最大値以下で指定してください。"
                ElseIf col.IsUnique And col.NullRate = 0# Then
                    If (nMax - nMin + 1#) < CDbl(recordCount) Then
                        errors.Add label & "重複禁止が指定されていますが、値域の候補数 (" & _
                                   Format$(nMax - nMin + 1#, "#,##0") & ") が生成件数 (" & _
                                   Format$(recordCount, "#,##0") & ") 未満です。"
                    End If
                End If
            End If

        Case TYPE_DECIMAL
            If Not modUtils.IsStrictNumber(col.MinVal) Or Not modUtils.IsStrictNumber(col.MaxVal) Then
                errors.Add label & "最小値と最大値はどちらも数値で入力してください。"
            Else
                nMin = CDbl(Trim$(col.MinVal))
                nMax = CDbl(Trim$(col.MaxVal))
                If nMin > nMax Then
                    errors.Add label & "最小値は最大値以下で指定してください。"
                End If
            End If

        Case TYPE_DATE
            If Not modUtils.IsStrictDateYMD(col.MinVal, dMin) Then
                errors.Add label & "開始日は YYYY/MM/DD 形式の有効な日付で入力してください。"
            End If
            If Not modUtils.IsStrictDateYMD(col.MaxVal, dMax) Then
                errors.Add label & "終了日は YYYY/MM/DD 形式の有効な日付で入力してください。"
            End If
            If modUtils.IsStrictDateYMD(col.MinVal, dMin) And modUtils.IsStrictDateYMD(col.MaxVal, dMax) Then
                If dMin > dMax Then
                    errors.Add label & "開始日は終了日以前の日付を指定してください。"
                End If
            End If

        Case TYPE_TIME
            If Not modUtils.IsStrictTimeHMS(col.MinVal, sMin) Then
                errors.Add label & "開始時刻は HH:MM:SS (または HH:MM) 形式で入力してください。"
            End If
            If Not modUtils.IsStrictTimeHMS(col.MaxVal, sMax) Then
                errors.Add label & "終了時刻は HH:MM:SS (または HH:MM) 形式で入力してください。"
            End If
            If modUtils.IsStrictTimeHMS(col.MinVal, sMin) And modUtils.IsStrictTimeHMS(col.MaxVal, sMax) Then
                If sMin > sMax Then
                    errors.Add label & "開始時刻は終了時刻以前を指定してください。"
                End If
            End If

        Case TYPE_RAND_STR
            If Len(Trim$(col.LengthStr)) > 0 Then
                If Not modUtils.TryParseLong(col.LengthStr, lenVal) Then
                    errors.Add label & "文字数は1以上の整数で指定してください。"
                ElseIf lenVal < 1 Or lenVal > 10000 Then
                    errors.Add label & "文字数は1～10000の範囲で指定してください。"
                Else
                    col.LengthVal = lenVal
                End If
            Else
                If Not modUtils.TryParseLong(col.MinVal, minLen) Or Not modUtils.TryParseLong(col.MaxVal, maxLen) Then
                    errors.Add label & "文字数 (E列) が空欄の場合、最小文字数 (G列) と最大文字数 (H列) を整数で入力してください。"
                ElseIf minLen < 1 Or maxLen > 10000 Or minLen > maxLen Then
                    errors.Add label & "文字数範囲は 1 <= 最小 <= 最大 <= 10000 で指定してください。"
                End If
            End If

        Case TYPE_FIXED
            If Len(col.RefValue) = 0 Then
                errors.Add label & "J列に固定値を入力してください。"
            End If

        Case TYPE_FULL_NAME
            Call CheckStandardDictAvailable(typeDicts, DICT_LAST_NAME, label, errors)
            Call CheckStandardDictAvailable(typeDicts, DICT_FIRST_NAME, label, errors)

        Case TYPE_ADDRESS
            Call CheckStandardDictAvailable(typeDicts, DICT_PREF, label, errors)
            Call CheckStandardDictAvailable(typeDicts, DICT_CITY, label, errors)

        Case TYPE_PHONE
            If col.IsUnique And col.NullRate = 0# And recordCount > 10000 Then
                errors.Add label & "電話番号は下4桁 (0000～9999: 最大10,000通り) のため、NULL率0%で10,001件以上の重複禁止生成はできません。"
            End If

        Case TYPE_DICT_LIST
            dictName = Trim$(col.RefValue)
            If Len(dictName) = 0 Then
                errors.Add label & "J列に辞書名を指定してください。"
            ElseIf Not typeDicts.Exists(dictName) Then
                errors.Add label & "指定された辞書「" & dictName & "」が type シートに見つかりません。"
            ElseIf IsEmpty(typeDicts(dictName)) Then
                errors.Add label & "辞書「" & dictName & "」の候補値が1件も登録されていません。"
            Else
                dictArr = typeDicts(dictName)
                dictCount = UBound(dictArr) - LBound(dictArr) + 1
                If col.IsUnique And col.NullRate = 0# And dictCount < recordCount Then
                    errors.Add label & "重複禁止 (NULL率0%) ですが、辞書「" & dictName & "」の候補数 (" & _
                               CStr(dictCount) & "件) が生成件数 (" & CStr(recordCount) & "件) 未満です。"
                End If
            End If

        Case TYPE_FORMULA
            If Len(Trim$(col.RefValue)) = 0 Then
                errors.Add label & "J列にExcel数式を入力してください。"
            ElseIf Left$(Trim$(col.RefValue), 1) <> "=" Then
                errors.Add label & "Excel数式は先頭を '=' から入力してください。"
            End If
    End Select
End Sub

' 標準辞書の存在と候補1件以上を確認する
Private Sub CheckStandardDictAvailable(ByVal typeDicts As Object, ByVal dictName As String, _
                                       ByVal label As String, ByRef errors As Collection)
    If Not typeDicts.Exists(dictName) Then
        errors.Add label & "標準辞書「" & dictName & "」が type シートに見つかりません。"
    ElseIf IsEmpty(typeDicts(dictName)) Then
        errors.Add label & "標準辞書「" & dictName & "」の候補値が空です。"
    End If
End Sub

' 数式文字列から {項目名} プレースホルダを重複排除で抽出する
Public Function ExtractFormulaPlaceholders(ByVal formulaStr As String, ByRef outSyntaxErr As String) As Collection
    Dim res As Collection
    Dim seen As Object
    Dim i As Long
    Dim openPos As Long
    Dim closePos As Long
    Dim innerName As String
    Dim nestedPos As Long

    Set res = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    outSyntaxErr = ""

    i = 1
    Do While i <= Len(formulaStr)
        openPos = InStr(i, formulaStr, "{", vbBinaryCompare)
        If openPos = 0 Then Exit Do

        closePos = InStr(openPos + 1, formulaStr, "}", vbBinaryCompare)
        If closePos = 0 Then
            outSyntaxErr = "数式内のプレースホルダ '{' に対応する '}' がありません。"
            Exit Function
        End If

        nestedPos = InStr(openPos + 1, formulaStr, "{", vbBinaryCompare)
        If nestedPos > 0 And nestedPos < closePos Then
            outSyntaxErr = "数式内のプレースホルダ '{...}' がネストしています。"
            Exit Function
        End If

        innerName = Mid$(formulaStr, openPos + 1, closePos - openPos - 1)
        If Len(Trim$(innerName)) = 0 Then
            outSyntaxErr = "数式内に空のプレースホルダ '{}' があります。"
            Exit Function
        End If

        If Not seen.Exists(innerName) Then
            seen.Add innerName, True
            res.Add innerName
        End If
        i = closePos + 1
    Loop

    Set ExtractFormulaPlaceholders = res
End Function

' Excel数式列の参照整合性を検証し、Kahn法トポロジカルソートで循環参照検知と評価順算出を行う
Private Sub ValidateFormulaDependencies(ByRef activeCols() As tColumnDef, ByVal activeCount As Long, _
                                        ByVal nameToIdx As Object, ByVal dupNames As Object, _
                                        ByRef formulaEvalOrder() As Long, ByRef formulaCount As Long, _
                                        ByRef errors As Collection)
    Dim i As Long
    Dim j As Long
    Dim ph As Variant
    Dim phName As String
    Dim phList As Collection
    Dim syntaxErr As String
    Dim targetIdx As Long
    Dim refIdx As Long
    Dim label As String
    Dim adj() As Object
    Dim inDegree() As Long
    Dim isFormula() As Boolean
    Dim queue() As Long
    Dim qHead As Long
    Dim qTail As Long
    Dim ordered() As Long
    Dim ordCnt As Long
    Dim u As Long
    Dim vKey As Variant
    Dim v As Long

    ReDim isFormula(1 To activeCount)
    ReDim inDegree(1 To activeCount)
    ReDim adj(1 To activeCount)
    For i = 1 To activeCount
        Set adj(i) = CreateObject("Scripting.Dictionary")
    Next i

    formulaCount = 0
    For i = 1 To activeCount
        If activeCols(i).DataType = TYPE_FORMULA Then
            isFormula(i) = True
            formulaCount = formulaCount + 1
        End If
    Next i

    If formulaCount = 0 Then Exit Sub

    For i = 1 To activeCount
        If isFormula(i) Then
            label = CStr(activeCols(i).RowIndex) & "行目 (" & activeCols(i).ColName & "): "
            Set phList = ExtractFormulaPlaceholders(activeCols(i).RefValue, syntaxErr)
            If Len(syntaxErr) > 0 Then
                errors.Add label & syntaxErr
            Else
                For Each ph In phList
                    phName = CStr(ph)
                    If Not nameToIdx.Exists(phName) Then
                        errors.Add label & "数式が参照している項目「{" & phName & "}」は有効項目一覧に存在しません。"
                    ElseIf dupNames.Exists(phName) Then
                        errors.Add label & "数式が参照している項目名「" & phName & "」が有効項目内で重複しています。"
                    Else
                        refIdx = CLng(nameToIdx(phName))
                        If refIdx = i Then
                            errors.Add label & "数式が自分自身「{" & phName & "}」を参照しています (自己参照禁止)。"
                        ElseIf isFormula(refIdx) Then
                            If Not adj(refIdx).Exists(i) Then
                                adj(refIdx).Add i, True
                                inDegree(i) = inDegree(i) + 1
                            End If
                        End If
                    End If
                Next ph
            End If
        End If
    Next i

    If errors.Count > 0 Then Exit Sub

    ' Kahn法による循環参照チェックおよび評価順の決定
    ReDim queue(1 To activeCount)
    ReDim ordered(1 To formulaCount)
    qHead = 1
    qTail = 0
    ordCnt = 0

    For i = 1 To activeCount
        If isFormula(i) And inDegree(i) = 0 Then
            qTail = qTail + 1
            queue(qTail) = i
        End If
    Next i

    Do While qHead <= qTail
        u = queue(qHead)
        qHead = qHead + 1
        ordCnt = ordCnt + 1
        ordered(ordCnt) = u

        For Each vKey In adj(u).Keys
            v = CLng(vKey)
            inDegree(v) = inDegree(v) - 1
            If inDegree(v) = 0 Then
                qTail = qTail + 1
                queue(qTail) = v
            End If
        Next vKey
    Loop

    If ordCnt < formulaCount Then
        errors.Add "Excel数式項目間で循環参照が検出されました。相互参照を解消してください。"
        Exit Sub
    End If

    formulaEvalOrder = ordered
End Sub
