Attribute VB_Name = "modTypeDict"
Option Explicit

'===============================================================================
' モジュール名: modTypeDict
' 概要        : type シート上の辞書データ (列単位の縦持ちマスタ) の読込、
'               キャッシュ化、およびテンプレート読込時の追加・上書きを行う。
'===============================================================================

' type シートの全辞書を読み込み Dictionary(辞書名 -> 1次元String配列) で返す
Public Function LoadAllDictionaries() As Object
    Dim dictMap As Object
    Dim ws As Worksheet
    Dim lastCol As Long
    Dim c As Long
    Dim dictName As String
    Dim values() As String
    Dim valCount As Long

    Set dictMap = CreateObject("Scripting.Dictionary")
    If Not modUtils.SheetExists(ThisWorkbook, SHEET_TYPE) Then
        Set LoadAllDictionaries = dictMap
        Exit Function
    End If

    Set ws = ThisWorkbook.Worksheets(SHEET_TYPE)
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    If lastCol = 1 And Len(Trim$(CStr(ws.Cells(1, 1).Value))) = 0 Then
        Set LoadAllDictionaries = dictMap
        Exit Function
    End If

    For c = 1 To lastCol
        dictName = Trim$(CStr(ws.Cells(1, c).Value))
        If Len(dictName) > 0 Then
            If Not dictMap.Exists(dictName) Then
                valCount = ReadColumnValues(ws, c, values)
                If valCount > 0 Then
                    dictMap.Add dictName, values
                Else
                    ' 候補0件の空辞書も登録有無の判別用に Empty を保持
                    dictMap.Add dictName, Empty
                End If
            End If
        End If
    Next c

    Set LoadAllDictionaries = dictMap
End Function

' 指定列の3行目以降の非空セルを1次元String配列へ詰めて件数を返す
Private Function ReadColumnValues(ByVal ws As Worksheet, ByVal colIdx As Long, ByRef outValues() As String) As Long
    Dim lastRow As Long
    Dim r As Long
    Dim rawArr As Variant
    Dim buf() As String
    Dim cnt As Long
    Dim cellStr As String

    lastRow = ws.Cells(ws.Rows.Count, colIdx).End(xlUp).Row
    If lastRow < 3 Then
        ReadColumnValues = 0
        Exit Function
    End If

    rawArr = modUtils.ReadRangeAs2DArray(ws.Range(ws.Cells(3, colIdx), ws.Cells(lastRow, colIdx)))
    ReDim buf(0 To (lastRow - 3))
    cnt = 0

    For r = 1 To UBound(rawArr, 1)
        If Not IsError(rawArr(r, 1)) Then
            cellStr = CStr(rawArr(r, 1))
            If Len(cellStr) > 0 Then
                buf(cnt) = cellStr
                cnt = cnt + 1
            End If
        End If
    Next r

    If cnt > 0 Then
        ReDim Preserve buf(0 To cnt - 1)
        outValues = buf
    End If
    ReadColumnValues = cnt
End Function

' 指定辞書名の2行目 (説明・メモ) を取得する
Public Function GetDictionaryDesc(ByVal dictName As String) As String
    Dim ws As Worksheet
    Dim colIdx As Long

    If Not modUtils.SheetExists(ThisWorkbook, SHEET_TYPE) Then Exit Function
    Set ws = ThisWorkbook.Worksheets(SHEET_TYPE)
    colIdx = FindDictionaryColumn(ws, dictName)
    If colIdx > 0 Then
        GetDictionaryDesc = CStr(ws.Cells(2, colIdx).Value)
    End If
End Function

' 指定辞書名の候補値を1次元String配列として取得し件数を返す
Public Function GetDictionaryValues(ByVal dictName As String, ByRef outValues() As String) As Long
    Dim ws As Worksheet
    Dim colIdx As Long

    If Not modUtils.SheetExists(ThisWorkbook, SHEET_TYPE) Then Exit Function
    Set ws = ThisWorkbook.Worksheets(SHEET_TYPE)
    colIdx = FindDictionaryColumn(ws, dictName)
    If colIdx > 0 Then
        GetDictionaryValues = ReadColumnValues(ws, colIdx, outValues)
    End If
End Function

' 辞書名に一致する列番号を返す (見つからなければ 0)
Public Function FindDictionaryColumn(ByVal ws As Worksheet, ByVal dictName As String) As Long
    Dim lastCol As Long
    Dim c As Long
    Dim targetName As String

    targetName = Trim$(dictName)
    If Len(targetName) = 0 Then Exit Function

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If StrComp(Trim$(CStr(ws.Cells(1, c).Value)), targetName, vbBinaryCompare) = 0 Then
            FindDictionaryColumn = c
            Exit Function
        End If
    Next c
End Function

' 辞書を type シートへ登録または上書きする (1行目に同名列があれば上書き、なければ右端空き列へ追加)
Public Sub UpsertDictionary(ByVal dictName As String, ByVal desc As String, ByRef values() As String, ByVal valCount As Long)
    Dim ws As Worksheet
    Dim targetCol As Long
    Dim lastRow As Long
    Dim outArr() As String
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_TYPE)
    targetCol = FindDictionaryColumn(ws, dictName)

    If targetCol = 0 Then
        ' 左詰め原則に従い1行目の最終入力列の次列 (A1が空ならA列) へ配置
        targetCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If targetCol = 1 And Len(Trim$(CStr(ws.Cells(1, 1).Value))) = 0 Then
            targetCol = 1
        Else
            targetCol = targetCol + 1
        End If
    Else
        lastRow = ws.Cells(ws.Rows.Count, targetCol).End(xlUp).Row
        If lastRow >= 2 Then
            ws.Range(ws.Cells(2, targetCol), ws.Cells(lastRow, targetCol)).ClearContents
        End If
    End If

    ws.Columns(targetCol).NumberFormatLocal = "@"
    ws.Columns(targetCol).ColumnWidth = 16
    ws.Cells(1, targetCol).Value = dictName
    ws.Cells(2, targetCol).Value = desc

    ' 新規追加列にも既存ヘッダに近い視認性スタイルを適用
    ws.Cells(1, targetCol).Font.Bold = True
    ws.Cells(1, targetCol).Interior.Color = RGB(221, 235, 247)
    ws.Cells(2, targetCol).Interior.Color = RGB(242, 242, 242)
    ws.Cells(2, targetCol).Font.Color = RGB(89, 89, 89)

    If valCount > 0 Then
        ReDim outArr(1 To valCount, 1 To 1)
        For i = 0 To valCount - 1
            outArr(i + 1, 1) = values(i)
        Next i
        ws.Range(ws.Cells(3, targetCol), ws.Cells(2 + valCount, targetCol)).Value = outArr
    End If
End Sub
