Attribute VB_Name = "modUtils"
Option Explicit

'===============================================================================
' モジュール名: modUtils
' 概要        : 文字コード付きファイル入出力、日時・数値の厳密検証、
'               高精度乱数、Excel範囲読取等の共通ユーティリティを提供する。
'===============================================================================

' 指定した文字コードでテキストファイルを保存する (UTF-8 BOM有無 / Shift-JIS)
Public Sub WriteTextFileWithEncoding(ByVal filePath As String, ByVal textData As String, ByVal encName As String)
    Dim stText As Object
    Dim stBin As Object
    Dim byteSize As Long

    Set stText = CreateObject("ADODB.Stream")
    stText.Type = 2 ' adTypeText

    Select Case encName
        Case "UTF-8(BOMなし)"
            stText.Charset = "UTF-8"
            stText.Open
            If Len(textData) > 0 Then
                stText.WriteText textData, 0
            End If
            ' UTF-8 の先頭BOM (3バイト) を切り落としてバイナリストリームへ複製
            stText.Position = 0
            stText.Type = 1 ' adTypeBinary
            byteSize = stText.Size

            Set stBin = CreateObject("ADODB.Stream")
            stBin.Type = 1 ' adTypeBinary
            stBin.Open
            If byteSize > 3 Then
                stText.Position = 3
                stText.CopyTo stBin
            End If
            stBin.SaveToFile filePath, 2 ' adSaveCreateOverWrite
            stBin.Close
            stText.Close

        Case "UTF-8(BOMあり)"
            stText.Charset = "UTF-8"
            stText.Open
            If Len(textData) > 0 Then
                stText.WriteText textData, 0
            End If
            stText.SaveToFile filePath, 2 ' adSaveCreateOverWrite
            stText.Close

        Case "Shift-JIS"
            stText.Charset = "Shift-JIS"
            stText.Open
            If Len(textData) > 0 Then
                stText.WriteText textData, 0
            End If
            stText.SaveToFile filePath, 2 ' adSaveCreateOverWrite
            stText.Close

        Case Else
            Err.Raise vbObjectError + 1001, "WriteTextFileWithEncoding", "未対応の文字コード指定です: " & encName
    End Select
End Sub

' UTF-8 テキストファイルを読み込む (先頭BOMがあれば自動除去する)
Public Function ReadUtf8TextFile(ByVal filePath As String) As String
    Dim st As Object
    Dim content As String

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2 ' adTypeText
    st.Charset = "UTF-8"
    st.Open
    st.LoadFromFile filePath
    content = st.ReadText(-1) ' adReadAll
    st.Close

    If Len(content) > 0 Then
        If AscW(Left$(content, 1)) = &HFEFF Then
            content = Mid$(content, 2)
        End If
    End If

    ReadUtf8TextFile = content
End Function

' YYYY/MM/DD 形式を厳密に検証し、妥当な日付なら outDate へ格納する
Public Function IsStrictDateYMD(ByVal s As String, Optional ByRef outDate As Date) As Boolean
    Dim strVal As String
    Dim yStr As String
    Dim mStr As String
    Dim dStr As String
    Dim y As Long
    Dim m As Long
    Dim d As Long
    Dim dt As Date

    strVal = Trim$(s)
    If Len(strVal) <> 10 Then Exit Function
    If Mid$(strVal, 5, 1) <> "/" Or Mid$(strVal, 8, 1) <> "/" Then Exit Function

    yStr = Left$(strVal, 4)
    mStr = Mid$(strVal, 6, 2)
    dStr = Right$(strVal, 2)
    If Not IsDigitsOnly(yStr) Or Not IsDigitsOnly(mStr) Or Not IsDigitsOnly(dStr) Then Exit Function

    y = CLng(yStr)
    m = CLng(mStr)
    d = CLng(dStr)
    If y < 1900 Or y > 9999 Then Exit Function
    If m < 1 Or m > 12 Then Exit Function
    If d < 1 Or d > 31 Then Exit Function

    dt = DateSerial(y, m, d)
    If Year(dt) <> y Or Month(dt) <> m Or Day(dt) <> d Then Exit Function

    outDate = dt
    IsStrictDateYMD = True
End Function

' HH:MM:SS または HH:MM 形式を厳密に検証し、0時からの秒数を outSeconds へ格納する
Public Function IsStrictTimeHMS(ByVal s As String, Optional ByRef outSeconds As Long) As Boolean
    Dim strVal As String
    Dim parts() As String
    Dim h As Long
    Dim m As Long
    Dim sec As Long

    strVal = Trim$(s)
    If Len(strVal) <> 8 And Len(strVal) <> 5 Then Exit Function

    parts = Split(strVal, ":")
    If Len(strVal) = 8 Then
        If UBound(parts) <> 2 Then Exit Function
        If Len(parts(0)) <> 2 Or Len(parts(1)) <> 2 Or Len(parts(2)) <> 2 Then Exit Function
        If Not IsDigitsOnly(parts(0)) Or Not IsDigitsOnly(parts(1)) Or Not IsDigitsOnly(parts(2)) Then Exit Function
        h = CLng(parts(0))
        m = CLng(parts(1))
        sec = CLng(parts(2))
    Else
        If UBound(parts) <> 1 Then Exit Function
        If Len(parts(0)) <> 2 Or Len(parts(1)) <> 2 Then Exit Function
        If Not IsDigitsOnly(parts(0)) Or Not IsDigitsOnly(parts(1)) Then Exit Function
        h = CLng(parts(0))
        m = CLng(parts(1))
        sec = 0
    End If

    If h < 0 Or h > 23 Then Exit Function
    If m < 0 Or m > 59 Then Exit Function
    If sec < 0 Or sec > 59 Then Exit Function

    outSeconds = h * 3600& + m * 60& + sec
    IsStrictTimeHMS = True
End Function

' 半角数字のみで構成されているか判定する
Public Function IsDigitsOnly(ByVal s As String) As Boolean
    Dim i As Long
    Dim ch As Integer

    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next i
    IsDigitsOnly = True
End Function

' 符号付き整数として厳密に妥当か判定する (空白や小数点を許容しない)
Public Function IsStrictInteger(ByVal s As String) As Boolean
    Dim strVal As String
    Dim body As String
    Dim tmp As Variant

    strVal = Trim$(s)
    If Len(strVal) = 0 Then Exit Function

    If Left$(strVal, 1) = "-" Or Left$(strVal, 1) = "+" Then
        body = Mid$(strVal, 2)
    Else
        body = strVal
    End If

    If Not IsDigitsOnly(body) Then Exit Function
    On Error GoTo ErrConv
    tmp = CDec(strVal)
    IsStrictInteger = True
    Exit Function
ErrConv:
    IsStrictInteger = False
End Function

' 文字列を安全に Long 型整数へ変換する (範囲外オーバーフロー時は False)
Public Function TryParseLong(ByVal s As String, ByRef outVal As Long) As Boolean
    If Not IsStrictInteger(s) Then Exit Function
    On Error GoTo ErrConv
    outVal = CLng(Trim$(s))
    TryParseLong = True
    Exit Function
ErrConv:
    TryParseLong = False
End Function

' Excelのエラー値 (CVErr) を標準表記文字列 (#VALUE! 等) へ変換する
Public Function ErrorValueToString(ByVal v As Variant) As String
    If Not IsError(v) Then Exit Function
    Select Case CStr(v)
        Case "Error 2000": ErrorValueToString = "#NULL!"
        Case "Error 2007": ErrorValueToString = "#DIV/0!"
        Case "Error 2015": ErrorValueToString = "#VALUE!"
        Case "Error 2023": ErrorValueToString = "#REF!"
        Case "Error 2029": ErrorValueToString = "#NAME?"
        Case "Error 2036": ErrorValueToString = "#NUM!"
        Case "Error 2042": ErrorValueToString = "#N/A"
        Case Else:         ErrorValueToString = CStr(v)
    End Select
End Function

' 符号付き実数として厳密に妥当か判定する (カンマや指数表記・全角数字を許容しない)
Public Function IsStrictNumber(ByVal s As String) As Boolean
    Dim strVal As String
    Dim i As Long
    Dim dotCount As Long
    Dim digitCount As Long
    Dim ch As String
    Dim code As Integer
    Dim tmp As Double

    strVal = Trim$(s)
    If Len(strVal) = 0 Then Exit Function

    i = 1
    If Left$(strVal, 1) = "-" Or Left$(strVal, 1) = "+" Then
        i = 2
    End If
    If i > Len(strVal) Then Exit Function

    Do While i <= Len(strVal)
        ch = Mid$(strVal, i, 1)
        code = AscW(ch)
        If code >= 48 And code <= 57 Then
            digitCount = digitCount + 1
        ElseIf ch = "." Then
            dotCount = dotCount + 1
            If dotCount > 1 Then Exit Function
        Else
            Exit Function
        End If
        i = i + 1
    Loop

    If digitCount = 0 Then Exit Function
    On Error GoTo ErrConv
    tmp = CDbl(strVal)
    IsStrictNumber = True
    Exit Function
ErrConv:
    IsStrictNumber = False
End Function

' 2回の Rnd() を合成して約48bit精度の [0, 1) 一様乱数を返す
Public Function RandDouble01() As Double
    Dim r As Double
    r = (CDbl(Rnd()) + CDbl(Rnd()) / 16777216#)
    If r >= 1# Then r = 0.999999999999
    If r < 0# Then r = 0#
    RandDouble01 = r
End Function

' 列番号 (1始まり) を Excel 列記号 (A, B, ..., AA) へ変換する
Public Function ColNumToLetter(ByVal colNum As Long) As String
    Dim n As Long
    Dim modVal As Long
    Dim res As String

    n = colNum
    res = ""
    Do While n > 0
        modVal = (n - 1) Mod 26
        res = Chr$(65 + modVal) & res
        n = (n - modVal - 1) \ 26
    Loop
    ColNumToLetter = res
End Function

' ファイル名単体 (拡張子なし) に禁則文字やOS予約名が含まれないか検証する
Public Function IsValidFileName(ByVal fileName As String, ByRef errMsg As String) As Boolean
    Dim trimmed As String
    Dim badChars As Variant
    Dim i As Long
    Dim ch As Integer
    Dim upperName As String
    Dim reserved As Variant

    trimmed = Trim$(fileName)
    If Len(trimmed) = 0 Then
        errMsg = "ファイル名を入力してください。"
        Exit Function
    End If

    If Right$(trimmed, 1) = "." Or Right$(fileName, 1) = " " Then
        errMsg = "ファイル名の末尾にピリオドまたは空白は使用できません。"
        Exit Function
    End If

    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(badChars) To UBound(badChars)
        If InStr(1, trimmed, CStr(badChars(i)), vbBinaryCompare) > 0 Then
            errMsg = "ファイル名に使用できない文字 (" & CStr(badChars(i)) & ") が含まれています。"
            Exit Function
        End If
    Next i

    For i = 1 To Len(trimmed)
        ch = AscW(Mid$(trimmed, i, 1))
        If ch >= 0 And ch < 32 Then
            errMsg = "ファイル名に制御文字が含まれています。"
            Exit Function
        End If
    Next i

    upperName = UCase$(trimmed)
    reserved = Array("CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", _
                     "COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2", "LPT3", "LPT4", _
                     "LPT5", "LPT6", "LPT7", "LPT8", "LPT9")
    For i = LBound(reserved) To UBound(reserved)
        If upperName = CStr(reserved(i)) Then
            errMsg = "Windows の予約ファイル名 (" & trimmed & ") は使用できません。"
            Exit Function
        End If
    Next i

    IsValidFileName = True
End Function

' 出力先フォルダパスを解決する (空欄時はブックと同階層)
Public Function ResolveOutputFolder(ByVal configuredPath As String, ByRef errMsg As String) As String
    Dim pathStr As String

    pathStr = Trim$(configuredPath)
    If Len(pathStr) = 0 Then
        pathStr = ThisWorkbook.Path
        If Len(pathStr) = 0 Then
            errMsg = "出力先フォルダが空欄ですが、このブックがまだ保存されていないため出力先を特定できません。" & vbCrLf & _
                     "出力先フォルダを指定するか、先にブックを保存してください。"
            Exit Function
        End If
    End If

    If LCase$(Left$(pathStr, 7)) = "http://" Or LCase$(Left$(pathStr, 8)) = "https://" Then
        errMsg = "出力先がWeb URL (" & pathStr & ") になっています。ローカルフォルダまたは同期済みフォルダパスを指定してください。"
        Exit Function
    End If

    Do While Len(pathStr) > 3 And (Right$(pathStr, 1) = "\" Or Right$(pathStr, 1) = "/")
        pathStr = Left$(pathStr, Len(pathStr) - 1)
    Loop

    ResolveOutputFolder = pathStr
End Function

' フォルダの実在および書き込み権限を検証する
Public Function EnsureFolderWritable(ByVal folderPath As String, ByRef errMsg As String) As Boolean
    Dim fso As Object
    Dim probePath As String
    Dim fNum As Integer
    Dim errDesc As String

    If Len(folderPath) = 0 Then
        errMsg = "出力先フォルダパスが空です。"
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        errMsg = "出力先フォルダが存在しません: " & folderPath
        Exit Function
    End If

    probePath = folderPath
    If Right$(probePath, 1) <> "\" Then probePath = probePath & "\"
    probePath = probePath & "~tdg_write_test_" & Format$(Now, "yyyymmddhhnnss") & ".tmp"

    On Error GoTo ErrWrite
    fNum = FreeFile
    Open probePath For Output As #fNum
    Print #fNum, "test"
    Close #fNum
    Kill probePath
    EnsureFolderWritable = True
    Exit Function

ErrWrite:
    errDesc = Err.Description
    On Error Resume Next
    Close #fNum
    If fso.FileExists(probePath) Then Kill probePath
    errMsg = "出力先フォルダへ書き込みできません (" & errDesc & "): " & folderPath
End Function

' フォルダ選択ダイアログを表示し、選択されたパス (キャンセル時は空文字) を返す
Public Function PickFolderDialog(ByVal initDir As String) As String
    Dim dlg As Object
    Dim baseDir As String

    Set dlg = Application.FileDialog(DLG_FOLDER_PICKER)
    baseDir = Trim$(initDir)
    If Len(baseDir) = 0 Then baseDir = ThisWorkbook.Path

    With dlg
        .Title = "テストデータ出力先フォルダを選択"
        .AllowMultiSelect = False
        If Len(baseDir) > 0 Then
            If Right$(baseDir, 1) <> "\" Then baseDir = baseDir & "\"
            On Error Resume Next
            .InitialFileName = baseDir
            On Error GoTo 0
        End If
        If .Show = -1 Then
            PickFolderDialog = .SelectedItems(1)
        Else
            PickFolderDialog = ""
        End If
    End With
End Function

' Range の値を必ず 1始まりの2次元配列 (1 To r, 1 To c) として返す
Public Function ReadRangeAs2DArray(ByVal rng As Range) As Variant
    Dim v As Variant
    Dim arr() As Variant

    If rng.Rows.Count = 1 And rng.Columns.Count = 1 Then
        ReDim arr(1 To 1, 1 To 1)
        arr(1, 1) = rng.Value
        ReadRangeAs2DArray = arr
    Else
        v = rng.Value
        ReadRangeAs2DArray = v
    End If
End Function

' 時刻型フォーマット内の MM/mm/M/m を VBA Format の分指定子 nn/n へ変換する
Public Function NormalizeTimeFormatForVBA(ByVal fmt As String) As String
    Dim res As String
    Dim i As Long
    Dim inQuote As Boolean
    Dim ch As String
    Dim nextCh As String

    res = ""
    i = 1
    Do While i <= Len(fmt)
        ch = Mid$(fmt, i, 1)
        If ch = """" Then
            inQuote = Not inQuote
            res = res & ch
            i = i + 1
        ElseIf Not inQuote And UCase$(Mid$(fmt, i, 5)) = "AM/PM" Then
            res = res & Mid$(fmt, i, 5)
            i = i + 5
        ElseIf Not inQuote And UCase$(Mid$(fmt, i, 4)) = "AMPM" Then
            res = res & Mid$(fmt, i, 4)
            i = i + 4
        ElseIf Not inQuote And (ch = "M" Or ch = "m") Then
            If i < Len(fmt) Then
                nextCh = Mid$(fmt, i + 1, 1)
                If nextCh = "M" Or nextCh = "m" Then
                    res = res & "nn"
                    i = i + 2
                Else
                    res = res & "n"
                    i = i + 1
                End If
            Else
                res = res & "n"
                i = i + 1
            End If
        Else
            res = res & ch
            i = i + 1
        End If
    Loop

    NormalizeTimeFormatForVBA = res
End Function

' 指定ブック内にシートが存在するか判定する
Public Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, sheetName, vbTextCompare) = 0 Then
            SheetExists = True
            Exit Function
        End If
    Next ws
End Function

' ファイルが存在するか判定する
Public Function FileExists(ByVal filePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileExists = fso.FileExists(filePath)
End Function
