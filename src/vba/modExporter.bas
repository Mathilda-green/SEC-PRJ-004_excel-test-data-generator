Attribute VB_Name = "modExporter"
Option Explicit

'===============================================================================
' モジュール名: modExporter
' 概要        : data シートの現在の表示内容を走査し、設定に従って
'               XLSX または テキスト (CSV/TXT/拡張子なし) ファイルへ出力する。
'===============================================================================

' data シートの出力対象最終行・最終列を判定する
Public Function GetDataSheetRange(ByVal ws As Worksheet, ByRef lastRow As Long, ByRef lastCol As Long) As Boolean
    Dim c As Long
    Dim r As Long

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol = 1 And Len(Trim$(CStr(ws.Cells(1, 1).Value))) = 0 Then
        lastCol = 0
        lastRow = 0
        GetDataSheetRange = False
        Exit Function
    End If

    lastRow = 1
    For c = 1 To lastCol
        r = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If r > lastRow Then lastRow = r
    Next c

    GetDataSheetRange = True
End Function

' 出力設定と解決済みフォルダから出力ファイルフルパスを構築する
Public Function BuildOutputFilePath(ByRef cfg As tAppConfig, ByVal resolvedFolder As String) As String
    Dim baseName As String
    Dim extPart As String
    Dim fullName As String
    Dim sep As String

    baseName = Trim$(cfg.FileName)
    If cfg.AddTimestamp = "あり" Then
        baseName = baseName & "_" & Format$(Now, "yyyymmdd_hhnnss")
    End If

    If cfg.Extension = "なし" Then
        extPart = ""
    Else
        extPart = "." & cfg.Extension
    End If

    fullName = baseName & extPart
    If Right$(resolvedFolder, 1) = "\" Then sep = "" Else sep = "\"
    BuildOutputFilePath = resolvedFolder & sep & fullName
End Function

' data シートの内容をファイル出力する
Public Function ExportDataSheet(ByRef cfg As tAppConfig, ByVal resolvedFolder As String, _
                                ByRef outPath As String, ByRef outRowCount As Long, _
                                ByRef wasCancelled As Boolean, ByRef errMsg As String) As Boolean
    Dim wsData As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim startRow As Long
    Dim ans As VbMsgBoxResult

    wasCancelled = False
    outRowCount = 0
    errMsg = ""

    If Not modUtils.SheetExists(ThisWorkbook, SHEET_DATA) Then
        errMsg = "data シートが存在しません。"
        Exit Function
    End If

    Set wsData = ThisWorkbook.Worksheets(SHEET_DATA)
    If Not GetDataSheetRange(wsData, lastRow, lastCol) Then
        errMsg = "data シートの1行目 (ヘッダ) に出力対象のデータがありません。先に「データ作成」を実行してください。"
        Exit Function
    End If

    If cfg.HasHeader = "あり" Then
        startRow = 1
    Else
        startRow = 2
    End If

    If startRow > lastRow Then
        errMsg = "ヘッダ行出力が「なし」ですが、data シートに2行目以降のデータが存在しません。"
        Exit Function
    End If

    outRowCount = lastRow - startRow + 1
    outPath = BuildOutputFilePath(cfg, resolvedFolder)

    If modUtils.FileExists(outPath) Then
        ans = MsgBox("出力先に同名ファイルが既に存在します。上書きしますか？" & vbCrLf & vbCrLf & outPath, _
                     vbYesNo + vbQuestion + vbDefaultButton2, "上書き確認")
        If ans <> vbYes Then
            wasCancelled = True
            Exit Function
        End If
    End If

    If cfg.Extension = "xlsx" Then
        Call ExportToXlsx(wsData, startRow, lastRow, lastCol, outPath)
    Else
        Call ExportToText(wsData, cfg, startRow, lastRow, lastCol, outPath)
    End If

    ExportDataSheet = True
End Function

' XLSX 形式で新規ブックへ値＋文字列書式 (@) で保存する
Private Sub ExportToXlsx(ByVal wsData As Worksheet, ByVal startRow As Long, _
                         ByVal lastRow As Long, ByVal lastCol As Long, ByVal outPath As String)
    Dim rawArr As Variant
    Dim strArr() As String
    Dim rowCnt As Long
    Dim r As Long
    Dim c As Long
    Dim newWb As Workbook
    Dim newWs As Worksheet
    Dim targetRng As Range
    Dim prevAlerts As Boolean
    Dim errNum As Long
    Dim errSrc As String
    Dim errDesc As String

    Application.StatusBar = "Excelファイル (xlsx) 出力中..."
    rawArr = modUtils.ReadRangeAs2DArray(wsData.Range(wsData.Cells(startRow, 1), wsData.Cells(lastRow, lastCol)))
    rowCnt = lastRow - startRow + 1
    ReDim strArr(1 To rowCnt, 1 To lastCol)

    For r = 1 To rowCnt
        For c = 1 To lastCol
            If IsError(rawArr(r, c)) Then
                strArr(r, c) = modUtils.ErrorValueToString(rawArr(r, c))
            ElseIf IsEmpty(rawArr(r, c)) Then
                strArr(r, c) = ""
            Else
                strArr(r, c) = CStr(rawArr(r, c))
            End If
        Next c
    Next r

    Set newWb = Workbooks.Add(xlWBATWorksheet)
    On Error GoTo ErrCleanup
    Set newWs = newWb.Worksheets(1)
    Set targetRng = newWs.Range(newWs.Cells(1, 1), newWs.Cells(rowCnt, lastCol))
    targetRng.NumberFormatLocal = "@"
    targetRng.Value = strArr

    prevAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    newWb.SaveAs Filename:=outPath, FileFormat:=51 ' xlOpenXMLWorkbook
    Application.DisplayAlerts = prevAlerts
    newWb.Close SaveChanges:=False
    Exit Sub

ErrCleanup:
    errNum = Err.Number
    errSrc = Err.Source
    errDesc = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = prevAlerts
    If Not newWb Is Nothing Then newWb.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Sub

' テキスト形式 (csv / txt / なし) で一律 "..." 囲み＋指定文字コード・改行コード出力する
Private Sub ExportToText(ByVal wsData As Worksheet, ByRef cfg As tAppConfig, _
                         ByVal startRow As Long, ByVal lastRow As Long, _
                         ByVal lastCol As Long, ByVal outPath As String)
    Dim delimStr As String
    Dim newlineStr As String
    Dim rawArr As Variant
    Dim rowCnt As Long
    Dim lines() As String
    Dim rowCells() As String
    Dim r As Long
    Dim c As Long
    Dim cellStr As String
    Dim fullText As String

    Select Case cfg.DelimiterType
        Case "カンマ":   delimStr = ","
        Case "タブ":     delimStr = vbTab
        Case "パイプ":   delimStr = "|"
        Case "スペース": delimStr = " "
        Case "任意":     delimStr = cfg.CustomDelimiter
        Case Else:       delimStr = ","
    End Select

    If cfg.NewlineCode = "LF" Then
        newlineStr = vbLf
    Else
        newlineStr = vbCrLf
    End If

    Application.StatusBar = "テキストデータ整形中..."
    rawArr = modUtils.ReadRangeAs2DArray(wsData.Range(wsData.Cells(startRow, 1), wsData.Cells(lastRow, lastCol)))
    rowCnt = lastRow - startRow + 1
    ReDim lines(1 To rowCnt)
    ReDim rowCells(1 To lastCol)

    ' 全項目に一律 "..." 囲み文字を付与 (全列空行も "","","" として出力)
    For r = 1 To rowCnt
        For c = 1 To lastCol
            If IsError(rawArr(r, c)) Then
                cellStr = modUtils.ErrorValueToString(rawArr(r, c))
            ElseIf IsEmpty(rawArr(r, c)) Then
                cellStr = ""
            Else
                cellStr = CStr(rawArr(r, c))
            End If
            rowCells(c) = """" & Replace(cellStr, """", """""") & """"
        Next c
        lines(r) = Join(rowCells, delimStr)
    Next r

    fullText = Join(lines, newlineStr) & newlineStr
    Application.StatusBar = "ファイル書き込み中..."
    Call modUtils.WriteTextFileWithEncoding(outPath, fullText, cfg.Encoding)
End Sub
