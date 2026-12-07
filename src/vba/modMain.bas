Attribute VB_Name = "modMain"
Option Explicit

'===============================================================================
' モジュール名: modMain
' 概要        : main シートのフォームコントロールボタンから呼び出される
'               UIエントリーポイントと、画面描画・再計算状態の安全な退避/復元を担う。
'===============================================================================

Private mSavedCalc As XlCalculation
Private mSavedScreen As Boolean
Private mSavedEvents As Boolean
Private mSavedAlerts As Boolean
Private mIsRunning As Boolean
Private mSilentMode As Boolean

' 自動テスト等からメッセージボックスを抑止するサイレントモードを設定する
Public Sub SetSilentMode(ByVal enabled As Boolean)
    mSilentMode = enabled
End Sub

' 処理開始時の Excel アプリケーション状態を退避して高速化設定を適用する
Public Sub BeginAppProcess(ByVal statusMsg As String)
    If Not mIsRunning Then
        mSavedScreen = Application.ScreenUpdating
        mSavedCalc = Application.Calculation
        mSavedEvents = Application.EnableEvents
        mSavedAlerts = Application.DisplayAlerts
        mIsRunning = True
    End If
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.StatusBar = statusMsg
End Sub

' 処理終了時・異常終了時に Excel アプリケーション状態を確実に復元する
Public Sub EndAppProcess()
    On Error Resume Next
    If mIsRunning Then
        Application.ScreenUpdating = mSavedScreen
        Application.Calculation = mSavedCalc
        Application.EnableEvents = mSavedEvents
        Application.DisplayAlerts = mSavedAlerts
        mIsRunning = False
    Else
        Application.ScreenUpdating = True
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
        Application.DisplayAlerts = True
    End If
    Application.StatusBar = False
End Sub

' 検証エラー一覧をメッセージボックス用文字列に整形する
Private Function FormatValidationErrors(ByVal errors As Collection) As String
    Dim arr() As String
    Dim i As Long
    Dim maxShow As Long

    maxShow = errors.Count
    If maxShow > 15 Then maxShow = 15

    ReDim arr(1 To maxShow)
    For i = 1 To maxShow
        arr(i) = "・" & CStr(errors(i))
    Next i

    FormatValidationErrors = Join(arr, vbCrLf)
    If errors.Count > 15 Then
        FormatValidationErrors = FormatValidationErrors & vbCrLf & "（他 " & CStr(errors.Count - 15) & " 件のエラーがあります）"
    End If
End Function

' [参照] ボタン: 出力先フォルダを選択して I4 セルへ設定する
Public Sub Btn_BrowseFolder()
    Dim ws As Worksheet
    Dim curPath As String
    Dim picked As String

    On Error GoTo ErrHandler
    Set ws = ThisWorkbook.Worksheets(SHEET_MAIN)
    curPath = Trim$(CStr(ws.Range(CELL_OUTPUT_FOLDER).Value))
    picked = modUtils.PickFolderDialog(curPath)
    If Len(picked) > 0 Then
        ws.Range(CELL_OUTPUT_FOLDER).Value = picked
    End If
    Exit Sub

ErrHandler:
    MsgBox "フォルダ選択中にエラーが発生しました。" & vbCrLf & _
           "エラー番号: " & Err.Number & vbCrLf & Err.Description, vbCritical, "エラー"
End Sub

' [データ作成] ボタン: 定義に基づきテストデータを生成し data シートへ展開する
Public Sub Btn_GenerateData()
    Dim cfg As tAppConfig
    Dim allCols() As tColumnDef
    Dim allCount As Long
    Dim activeCols() As tColumnDef
    Dim activeCount As Long
    Dim formulaEvalOrder() As Long
    Dim formulaCount As Long
    Dim typeDicts As Object
    Dim errors As Collection
    Dim ans As VbMsgBoxResult
    Dim t0 As Double
    Dim elapsed As Double
    Dim formulaErrCount As Long
    Dim genErrMsg As String
    Dim summaryMsg As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrHandler
    Set errors = New Collection

    cfg = modGenerator.ReadMainConfig()
    Call modValidator.ValidateConfigForGenerate(cfg, errors)

    Set typeDicts = modTypeDict.LoadAllDictionaries()
    allCount = modGenerator.ReadAllColumnDefs(allCols)
    Call modValidator.ValidateColumns(allCols, allCount, typeDicts, cfg.RecordCount, _
                                      activeCols, activeCount, formulaEvalOrder, formulaCount, errors)

    If errors.Count > 0 Then
        If Not mSilentMode Then
            MsgBox "入力内容に不備があるため処理を中断しました。" & vbCrLf & vbCrLf & _
                   FormatValidationErrors(errors), vbExclamation, "入力チェックエラー"
        End If
        Exit Sub
    End If

    If formulaCount > 0 And cfg.RecordCount > FORMULA_WARN_THRESHOLD Then
        If Not mSilentMode Then
            ans = MsgBox("有効項目に「Excel数式」型が含まれており、生成件数が " & _
                         Format$(cfg.RecordCount, "#,##0") & " 件を超えています。" & vbCrLf & _
                         "処理に時間がかかる場合があります。続行しますか？", _
                         vbYesNo + vbQuestion + vbDefaultButton2, "大量データ数式評価の確認")
            If ans <> vbYes Then Exit Sub
        End If
    End If

    t0 = Timer
    Call BeginAppProcess("テストデータを生成中...")

    If Not modGenerator.GenerateTestData(cfg, activeCols, activeCount, typeDicts, _
                                         formulaEvalOrder, formulaCount, formulaErrCount, genErrMsg) Then
        Call EndAppProcess
        If Not mSilentMode Then
            MsgBox genErrMsg, vbExclamation, "生成中断"
        End If
        Exit Sub
    End If

    elapsed = Timer - t0
    If elapsed < 0# Then elapsed = elapsed + 86400#

    Call EndAppProcess

    summaryMsg = "テストデータの生成が完了しました。" & vbCrLf & vbCrLf & _
                 "・生成件数: " & Format$(cfg.RecordCount, "#,##0") & " 件" & vbCrLf & _
                 "・有効項目数: " & CStr(activeCount) & " 項目" & vbCrLf & _
                 "・所要時間: " & Format$(elapsed, "0.00") & " 秒"
    If formulaErrCount > 0 Then
        summaryMsg = summaryMsg & vbCrLf & vbCrLf & _
                     "【警告】Excel数式の評価中に " & CStr(formulaErrCount) & " セルで数式エラー (#VALUE! 等) が発生しました。" & _
                     "data シートの内容を確認してください。"
        If Not mSilentMode Then MsgBox summaryMsg, vbExclamation, "データ作成完了（数式エラー警告）"
    Else
        If Not mSilentMode Then MsgBox summaryMsg, vbInformation, "データ作成完了"
    End If
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    Call EndAppProcess
    If Not mSilentMode Then
        MsgBox "データ作成中に予期しないエラーが発生しました。" & vbCrLf & _
               "エラー番号: " & errNum & vbCrLf & errDesc, vbCritical, "実行時エラー"
    End If
End Sub

' [ファイル出力] ボタン: data シートの現在内容を設定に従いファイル出力する
Public Sub Btn_ExportFile()
    Dim cfg As tAppConfig
    Dim errors As Collection
    Dim resolvedFolder As String
    Dim outPath As String
    Dim outRowCount As Long
    Dim wasCancelled As Boolean
    Dim errMsg As String
    Dim t0 As Double
    Dim elapsed As Double
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrHandler
    Set errors = New Collection

    cfg = modGenerator.ReadMainConfig()
    Call modValidator.ValidateConfigForExport(cfg, resolvedFolder, errors)
    If errors.Count > 0 Then
        If Not mSilentMode Then
            MsgBox "出力設定に不備があるため処理を中断しました。" & vbCrLf & vbCrLf & _
                   FormatValidationErrors(errors), vbExclamation, "出力設定エラー"
        End If
        Exit Sub
    End If

    t0 = Timer
    Call BeginAppProcess("ファイルを出力中...")

    If Not modExporter.ExportDataSheet(cfg, resolvedFolder, outPath, outRowCount, wasCancelled, errMsg) Then
        Call EndAppProcess
        If Not wasCancelled And Not mSilentMode Then
            MsgBox errMsg, vbExclamation, "ファイル出力中断"
        End If
        Exit Sub
    End If

    elapsed = Timer - t0
    If elapsed < 0# Then elapsed = elapsed + 86400#
    Call EndAppProcess

    If Not mSilentMode Then
        MsgBox "ファイル出力が完了しました。" & vbCrLf & vbCrLf & _
               "・出力先: " & outPath & vbCrLf & _
               "・出力行数: " & Format$(outRowCount, "#,##0") & " 行" & vbCrLf & _
               "・所要時間: " & Format$(elapsed, "0.00") & " 秒", vbInformation, "ファイル出力完了"
    End If
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    Call EndAppProcess
    If Not mSilentMode Then
        MsgBox "ファイル出力中に予期しないエラーが発生しました。" & vbCrLf & _
               "エラー番号: " & errNum & vbCrLf & errDesc, vbCritical, "実行時エラー"
    End If
End Sub

' [定義保存] ボタン: main の設定と参照中辞書を .tdt へ保存する
Public Sub Btn_SaveTemplate()
    Dim cfg As tAppConfig
    Dim allCols() As tColumnDef
    Dim allCount As Long
    Dim defName As String
    Dim picked As Variant
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrHandler
    cfg = modGenerator.ReadMainConfig()
    allCount = modGenerator.ReadAllColumnDefs(allCols)

    defName = Trim$(cfg.FileName)
    If Len(defName) = 0 Then defName = "template"
    defName = defName & "." & TDT_EXTENSION

    picked = Application.GetSaveAsFilename(InitialFileName:=defName, _
                                           FileFilter:="定義テンプレート (*." & TDT_EXTENSION & "),*." & TDT_EXTENSION, _
                                           Title:="定義テンプレートの保存")
    If VarType(picked) = vbBoolean Then Exit Sub

    Call BeginAppProcess("定義テンプレートを保存中...")
    Call modTemplate.SaveTemplateFile(CStr(picked), cfg, allCols, allCount)
    Call EndAppProcess

    MsgBox "定義テンプレートを保存しました。" & vbCrLf & CStr(picked), vbInformation, "定義保存完了"
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    Call EndAppProcess
    MsgBox "定義保存中にエラーが発生しました。" & vbCrLf & _
           "エラー番号: " & errNum & vbCrLf & errDesc, vbCritical, "実行時エラー"
End Sub

' [定義読込] ボタン: .tdt テンプレートを読み込み main / type へ反映する
Public Sub Btn_LoadTemplate()
    Dim picked As Variant
    Dim wasCancelled As Boolean
    Dim missingDicts As String
    Dim errMsg As String
    Dim msg As String
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrHandler
    picked = Application.GetOpenFilename(FileFilter:="定義テンプレート (*." & TDT_EXTENSION & "),*." & TDT_EXTENSION, _
                                       Title:="定義テンプレートの読込")
    If VarType(picked) = vbBoolean Then Exit Sub

    Call BeginAppProcess("定義テンプレートを読み込み中...")
    If Not modTemplate.LoadTemplateFile(CStr(picked), wasCancelled, missingDicts, errMsg) Then
        Call EndAppProcess
        If Not wasCancelled Then
            MsgBox errMsg, vbExclamation, "定義読込エラー"
        End If
        Exit Sub
    End If
    Call EndAppProcess

    msg = "定義テンプレートを読み込みました。" & vbCrLf & CStr(picked)
    If Len(missingDicts) > 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              "【注意】以下の辞書は type シートに未登録のため、生成前に type シートへ登録してください：" & vbCrLf & missingDicts
        MsgBox msg, vbExclamation, "定義読込完了（未登録辞書あり）"
    Else
        MsgBox msg, vbInformation, "定義読込完了"
    End If
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    Call EndAppProcess
    MsgBox "定義読込中にエラーが発生しました。" & vbCrLf & _
           "エラー番号: " & errNum & vbCrLf & errDesc, vbCritical, "実行時エラー"
End Sub

' [定義クリア] ボタン: 確認ダイアログ後、下部定義テーブル (B12:M211) を初期化する
Public Sub Btn_ClearDefinitions()
    Dim ans As VbMsgBoxResult
    Dim ws As Worksheet
    Dim errNum As Long
    Dim errDesc As String

    On Error GoTo ErrHandler
    ans = MsgBox("項目定義一覧（12～211行目）の入力内容をすべてクリアしますか？" & vbCrLf & _
                 "（※上部の生成設定・出力設定は保持されます）", _
                 vbYesNo + vbQuestion + vbDefaultButton2, "定義クリア確認")
    If ans <> vbYes Then Exit Sub

    Call BeginAppProcess("項目定義をクリア中...")
    Set ws = ThisWorkbook.Worksheets(SHEET_MAIN)
    ws.Range(ws.Cells(DEF_START_ROW, COL_ENABLED), ws.Cells(DEF_END_ROW, COL_NOTE)).ClearContents
    Call EndAppProcess

    MsgBox "項目定義一覧をクリアしました。", vbInformation, "定義クリア完了"
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    Call EndAppProcess
    MsgBox "定義クリア中にエラーが発生しました。" & vbCrLf & _
           "エラー番号: " & errNum & vbCrLf & errDesc, vbCritical, "実行時エラー"
End Sub
