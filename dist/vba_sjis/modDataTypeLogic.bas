Attribute VB_Name = "modDataTypeLogic"
Option Explicit

'===============================================================================
' モジュール名: modDataTypeLogic
' 概要        : オプション列 (key=value;...) のパース・検証、および
'               全15データ型のうち非数式14種のテストデータ生成ロジックを提供する。
'===============================================================================

Private Const POOL_UPPER As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
Private Const POOL_LOWER As String = "abcdefghijklmnopqrstuvwxyz"
Private Const POOL_NUM As String = "0123456789"
Private Const POOL_ALNUM_LOWER As String = "abcdefghijklmnopqrstuvwxyz0123456789"
Private Const POOL_HIRA As String = "あいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほまみむめもやゆよらりるれろわをん"
Private Const POOL_HKANA As String = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ"

' 指定文字列が定義済みの15データ型のいずれかに一致するか判定する
Public Function IsSupportedDataType(ByVal dataType As String) As Boolean
    Select Case dataType
        Case TYPE_SEQUENCE, TYPE_INTEGER, TYPE_DECIMAL, TYPE_BOOLEAN, TYPE_DATE, _
             TYPE_TIME, TYPE_RAND_STR, TYPE_FIXED, TYPE_FULL_NAME, TYPE_ADDRESS, _
             TYPE_ZIP_CODE, TYPE_EMAIL, TYPE_PHONE, TYPE_DICT_LIST, TYPE_FORMULA
            IsSupportedDataType = True
        Case Else
            IsSupportedDataType = False
    End Select
End Function

' 重複禁止制御の対象データ型か判定する (連番・固定値・Excel数式等は対象外)
Public Function IsUniqueSupportedType(ByVal dataType As String) As Boolean
    Select Case dataType
        Case TYPE_INTEGER, TYPE_DECIMAL, TYPE_RAND_STR, TYPE_EMAIL, TYPE_PHONE, TYPE_DICT_LIST
            IsUniqueSupportedType = True
        Case Else
            IsUniqueSupportedType = False
    End Select
End Function

' データ型ごとに許可されるオプションキー配列を返す
Private Function GetAllowedOptionKeys(ByVal dataType As String) As Variant
    Select Case dataType
        Case TYPE_SEQUENCE
            GetAllowedOptionKeys = Array("step", "prefix", "suffix")
        Case TYPE_DECIMAL
            GetAllowedOptionKeys = Array("scale")
        Case TYPE_BOOLEAN
            GetAllowedOptionKeys = Array("true", "false")
        Case TYPE_RAND_STR
            GetAllowedOptionKeys = Array("chars")
        Case TYPE_FULL_NAME
            GetAllowedOptionKeys = Array("sep")
        Case TYPE_ADDRESS
            GetAllowedOptionKeys = Array("street")
        Case TYPE_ZIP_CODE
            GetAllowedOptionKeys = Array("hyphen")
        Case TYPE_EMAIL
            GetAllowedOptionKeys = Array("domain", "prefix")
        Case TYPE_PHONE
            GetAllowedOptionKeys = Array("type", "hyphen")
        Case TYPE_FORMULA
            GetAllowedOptionKeys = Array("null_calc")
        Case Else
            GetAllowedOptionKeys = Array()
    End Select
End Function

' キー名が許可キー一覧に含まれているか判定する
Private Function IsKeyAllowed(ByVal keyName As String, ByVal allowedKeys As Variant) As Boolean
    Dim i As Long
    If Not IsArray(allowedKeys) Then Exit Function
    On Error GoTo EmptyArr
    If UBound(allowedKeys) < LBound(allowedKeys) Then Exit Function
    On Error GoTo 0

    For i = LBound(allowedKeys) To UBound(allowedKeys)
        If StrComp(keyName, CStr(allowedKeys(i)), vbBinaryCompare) = 0 Then
            IsKeyAllowed = True
            Exit Function
        End If
    Next i
    Exit Function
EmptyArr:
    IsKeyAllowed = False
End Function

' オプション文字列をパースし、未定義キーや不正値を検証する
Public Function ParseOptions(ByVal optStr As String, ByVal dataType As String, _
                             ByRef outDict As Object, ByRef errMsg As String) As Boolean
    Dim dict As Object
    Dim trimmedAll As String
    Dim tokens() As String
    Dim allowedKeys As Variant
    Dim i As Long
    Dim token As String
    Dim eqPos As Long
    Dim keyName As String
    Dim valStr As String

    Set dict = CreateObject("Scripting.Dictionary")
    trimmedAll = Trim$(optStr)
    If Len(trimmedAll) = 0 Then
        Set outDict = dict
        ParseOptions = True
        Exit Function
    End If

    allowedKeys = GetAllowedOptionKeys(dataType)
    tokens = Split(trimmedAll, ";")

    For i = LBound(tokens) To UBound(tokens)
        token = Trim$(tokens(i))
        If Len(token) > 0 Then
            eqPos = InStr(1, token, "=", vbBinaryCompare)
            If eqPos <= 1 Then
                errMsg = "オプション書式が不正です (key=value 形式で指定してください): " & token
                Exit Function
            End If

            keyName = LCase$(Trim$(Left$(token, eqPos - 1)))
            valStr = Trim$(Mid$(token, eqPos + 1))

            If Not IsKeyAllowed(keyName, allowedKeys) Then
                errMsg = "データ型「" & dataType & "」では未定義のオプションキーです: " & keyName
                Exit Function
            End If

            If dict.Exists(keyName) Then
                errMsg = "オプションキーが重複しています: " & keyName
                Exit Function
            End If

            If Not ValidateOptionValue(dataType, keyName, valStr, errMsg) Then
                Exit Function
            End If

            dict.Add keyName, valStr
        End If
    Next i

    Set outDict = dict
    ParseOptions = True
End Function

' 型別オプション値の妥当性を検証する
Private Function ValidateOptionValue(ByVal dataType As String, ByVal keyName As String, _
                                     ByVal valStr As String, ByRef errMsg As String) As Boolean
    Dim lowerVal As String
    Dim numVal As Long
    Dim parts() As String
    Dim i As Long
    Dim p As String

    lowerVal = LCase$(valStr)

    Select Case dataType
        Case TYPE_SEQUENCE
            If keyName = "step" Then
                If Not modUtils.IsStrictInteger(valStr) Then
                    errMsg = "連番の step オプションは整数で指定してください: " & valStr
                    Exit Function
                End If
            End If

        Case TYPE_DECIMAL
            If keyName = "scale" Then
                If Not modUtils.TryParseLong(valStr, numVal) Then
                    errMsg = "小数の scale オプションは 0～10 の整数で指定してください: " & valStr
                    Exit Function
                End If
                If numVal < 0 Or numVal > 10 Then
                    errMsg = "小数の scale オプションは 0～10 の範囲で指定してください: " & valStr
                    Exit Function
                End If
            End If

        Case TYPE_RAND_STR
            If keyName = "chars" Then
                If Len(lowerVal) = 0 Then
                    errMsg = "ランダム文字列の chars オプションが空です。"
                    Exit Function
                End If
                parts = Split(lowerVal, "+")
                For i = LBound(parts) To UBound(parts)
                    p = Trim$(parts(i))
                    Select Case p
                        Case "upper", "lower", "num", "hira", "hkana"
                            ' 有効
                        Case Else
                            errMsg = "ランダム文字列の chars に未対応の文字種が指定されています: " & p
                            Exit Function
                    End Select
                Next i
            End If

        Case TYPE_FULL_NAME
            If keyName = "sep" Then
                Select Case lowerVal
                    Case "full", "half", "none"
                    Case Else
                        errMsg = "氏名の sep オプションは full / half / none のいずれかを指定してください: " & valStr
                        Exit Function
                End Select
            End If

        Case TYPE_ADDRESS
            If keyName = "street" Then
                If lowerVal <> "true" And lowerVal <> "false" Then
                    errMsg = "住所の street オプションは true または false を指定してください: " & valStr
                    Exit Function
                End If
            End If

        Case TYPE_ZIP_CODE
            If keyName = "hyphen" Then
                If lowerVal <> "true" And lowerVal <> "false" Then
                    errMsg = "郵便番号の hyphen オプションは true または false を指定してください: " & valStr
                    Exit Function
                End If
            End If

        Case TYPE_EMAIL
            If keyName = "domain" Then
                If Len(valStr) = 0 Or InStr(1, valStr, "@", vbBinaryCompare) > 0 Then
                    errMsg = "メールアドレスの domain オプションが不正です (@ を含めずドメイン部のみ指定): " & valStr
                    Exit Function
                End If
            End If

        Case TYPE_PHONE
            If keyName = "type" Then
                If lowerVal <> "mobile" And lowerVal <> "fixed" Then
                    errMsg = "電話番号の type オプションは mobile または fixed を指定してください: " & valStr
                    Exit Function
                End If
            ElseIf keyName = "hyphen" Then
                If lowerVal <> "true" And lowerVal <> "false" Then
                    errMsg = "電話番号の hyphen オプションは true または false を指定してください: " & valStr
                    Exit Function
                End If
            End If

        Case TYPE_FORMULA
            If keyName = "null_calc" Then
                If lowerVal <> "true" And lowerVal <> "false" Then
                    errMsg = "Excel数式の null_calc オプションは true または false を指定してください: " & valStr
                    Exit Function
                End If
            End If
    End Select

    ValidateOptionValue = True
End Function

' パース済みオプション辞書から値を取得する (未指定時は defaultVal)
Public Function GetOptionString(ByVal optDict As Object, ByVal keyName As String, ByVal defaultVal As String) As String
    Dim k As String
    k = LCase$(keyName)
    If optDict Is Nothing Then
        GetOptionString = defaultVal
    ElseIf optDict.Exists(k) Then
        GetOptionString = CStr(optDict(k))
    Else
        GetOptionString = defaultVal
    End If
End Function

' 1項目1行分の値をデータ型に応じて生成する (Excel数式型は modGenerator 側で評価)
Public Function GenerateSingleValue(ByRef colDef As tColumnDef, ByVal rowIdx As Long, ByVal typeDicts As Object) As String
    Select Case colDef.DataType
        Case TYPE_SEQUENCE
            GenerateSingleValue = Gen_Sequence(colDef, rowIdx)
        Case TYPE_INTEGER
            GenerateSingleValue = Gen_Integer(colDef)
        Case TYPE_DECIMAL
            GenerateSingleValue = Gen_Decimal(colDef)
        Case TYPE_BOOLEAN
            GenerateSingleValue = Gen_Boolean(colDef)
        Case TYPE_DATE
            GenerateSingleValue = Gen_Date(colDef)
        Case TYPE_TIME
            GenerateSingleValue = Gen_Time(colDef)
        Case TYPE_RAND_STR
            GenerateSingleValue = Gen_RandomString(colDef)
        Case TYPE_FIXED
            GenerateSingleValue = Gen_Fixed(colDef)
        Case TYPE_FULL_NAME
            GenerateSingleValue = Gen_FullName(colDef, typeDicts)
        Case TYPE_ADDRESS
            GenerateSingleValue = Gen_Address(colDef, typeDicts)
        Case TYPE_ZIP_CODE
            GenerateSingleValue = Gen_ZipCode(colDef)
        Case TYPE_EMAIL
            GenerateSingleValue = Gen_Email(colDef)
        Case TYPE_PHONE
            GenerateSingleValue = Gen_Phone(colDef)
        Case TYPE_DICT_LIST
            GenerateSingleValue = Gen_DictList(colDef, typeDicts)
        Case Else
            GenerateSingleValue = ""
    End Select
End Function

' 1. 連番
Private Function Gen_Sequence(ByRef colDef As tColumnDef, ByVal rowIdx As Long) As String
    Dim startVal As Variant
    Dim stepVal As Variant
    Dim seqVal As Variant
    Dim prefixStr As String
    Dim suffixStr As String
    Dim body As String

    If Len(Trim$(colDef.MinVal)) > 0 Then
        startVal = CDec(Trim$(colDef.MinVal))
    Else
        startVal = CDec(1)
    End If

    stepVal = CDec(GetOptionString(colDef.ParsedOptions, "step", "1"))
    prefixStr = GetOptionString(colDef.ParsedOptions, "prefix", "")
    suffixStr = GetOptionString(colDef.ParsedOptions, "suffix", "")

    seqVal = startVal + CDec(rowIdx - 1) * stepVal

    If Len(colDef.FormatStr) > 0 Then
        body = Format$(seqVal, colDef.FormatStr)
    ElseIf colDef.LengthVal > 0 Then
        body = Format$(seqVal, String$(colDef.LengthVal, "0"))
    Else
        body = CStr(seqVal)
    End If

    Gen_Sequence = prefixStr & body & suffixStr
End Function

' 2. 整数
Private Function Gen_Integer(ByRef colDef As tColumnDef) As String
    Dim minV As Double
    Dim maxV As Double
    Dim span As Double
    Dim val As Double

    minV = CDbl(Trim$(colDef.MinVal))
    maxV = CDbl(Trim$(colDef.MaxVal))
    span = (maxV - minV) + 1#
    val = Int(minV + modUtils.RandDouble01() * span)

    If val < minV Then val = minV
    If val > maxV Then val = maxV

    If Len(colDef.FormatStr) > 0 Then
        Gen_Integer = Format$(val, colDef.FormatStr)
    Else
        Gen_Integer = Format$(val, "0")
    End If
End Function

' 3. 小数
Private Function Gen_Decimal(ByRef colDef As tColumnDef) As String
    Dim minV As Double
    Dim maxV As Double
    Dim scaleVal As Long
    Dim rawVal As Double
    Dim roundedVal As Double
    Dim defaultFmt As String

    minV = CDbl(Trim$(colDef.MinVal))
    maxV = CDbl(Trim$(colDef.MaxVal))
    scaleVal = CLng(GetOptionString(colDef.ParsedOptions, "scale", "2"))

    rawVal = minV + (maxV - minV) * modUtils.RandDouble01()
    roundedVal = WorksheetFunction.Round(rawVal, scaleVal)
    If roundedVal < minV Then roundedVal = minV
    If roundedVal > maxV Then roundedVal = maxV

    If Len(colDef.FormatStr) > 0 Then
        Gen_Decimal = Format$(roundedVal, colDef.FormatStr)
    ElseIf scaleVal = 0 Then
        Gen_Decimal = Format$(roundedVal, "0")
    Else
        defaultFmt = "0." & String$(scaleVal, "0")
        Gen_Decimal = Format$(roundedVal, defaultFmt)
    End If
End Function

' 4. 真偽値
Private Function Gen_Boolean(ByRef colDef As tColumnDef) As String
    Dim trueLabel As String
    Dim falseLabel As String

    trueLabel = GetOptionString(colDef.ParsedOptions, "true", "TRUE")
    falseLabel = GetOptionString(colDef.ParsedOptions, "false", "FALSE")

    If modUtils.RandDouble01() < 0.5 Then
        Gen_Boolean = trueLabel
    Else
        Gen_Boolean = falseLabel
    End If
End Function

' 5. 日付
Private Function Gen_Date(ByRef colDef As tColumnDef) As String
    Dim dMin As Date
    Dim dMax As Date
    Dim diffDays As Long
    Dim offsetDays As Long
    Dim picked As Date
    Dim fmt As String

    Call modUtils.IsStrictDateYMD(colDef.MinVal, dMin)
    Call modUtils.IsStrictDateYMD(colDef.MaxVal, dMax)
    diffDays = DateDiff("d", dMin, dMax)
    offsetDays = Int(modUtils.RandDouble01() * CDbl(diffDays + 1))
    If offsetDays > diffDays Then offsetDays = diffDays
    picked = DateAdd("d", offsetDays, dMin)

    fmt = colDef.FormatStr
    If Len(fmt) = 0 Then fmt = "YYYY/MM/DD"
    Gen_Date = Format$(picked, fmt)
End Function

' 6. 時刻
Private Function Gen_Time(ByRef colDef As tColumnDef) As String
    Dim secMin As Long
    Dim secMax As Long
    Dim secPicked As Long
    Dim h As Long
    Dim m As Long
    Dim s As Long
    Dim tVal As Date
    Dim fmt As String

    Call modUtils.IsStrictTimeHMS(colDef.MinVal, secMin)
    Call modUtils.IsStrictTimeHMS(colDef.MaxVal, secMax)

    secPicked = secMin + Int(modUtils.RandDouble01() * CDbl(secMax - secMin + 1))
    If secPicked > secMax Then secPicked = secMax

    h = secPicked \ 3600
    m = (secPicked Mod 3600) \ 60
    s = secPicked Mod 60
    tVal = TimeSerial(h, m, s)

    fmt = colDef.FormatStr
    If Len(fmt) = 0 Then fmt = "HH:MM:SS"
    Gen_Time = Format$(tVal, modUtils.NormalizeTimeFormatForVBA(fmt))
End Function

' 7. ランダム文字列
Private Function Gen_RandomString(ByRef colDef As tColumnDef) As String
    Dim charsOpt As String
    Dim pool As String
    Dim parts() As String
    Dim i As Long
    Dim targetLen As Long
    Dim minLen As Long
    Dim maxLen As Long
    Dim poolLen As Long
    Dim idx As Long
    Dim res As String

    charsOpt = LCase$(GetOptionString(colDef.ParsedOptions, "chars", "upper+lower+num"))
    parts = Split(charsOpt, "+")
    pool = ""

    For i = LBound(parts) To UBound(parts)
        Select Case Trim$(parts(i))
            Case "upper": pool = pool & POOL_UPPER
            Case "lower": pool = pool & POOL_LOWER
            Case "num":   pool = pool & POOL_NUM
            Case "hira":  pool = pool & POOL_HIRA
            Case "hkana": pool = pool & POOL_HKANA
        End Select
    Next i

    If colDef.LengthVal > 0 Then
        targetLen = colDef.LengthVal
    Else
        minLen = CLng(Trim$(colDef.MinVal))
        maxLen = CLng(Trim$(colDef.MaxVal))
        targetLen = minLen + Int(modUtils.RandDouble01() * CDbl(maxLen - minLen + 1))
        If targetLen > maxLen Then targetLen = maxLen
    End If

    poolLen = Len(pool)
    res = Space$(targetLen)
    For i = 1 To targetLen
        idx = Int(modUtils.RandDouble01() * CDbl(poolLen)) + 1
        If idx > poolLen Then idx = poolLen
        Mid$(res, i, 1) = Mid$(pool, idx, 1)
    Next i

    Gen_RandomString = res
End Function

' 8. 固定値
Private Function Gen_Fixed(ByRef colDef As tColumnDef) As String
    Gen_Fixed = colDef.RefValue
End Function

' 9. 氏名
Private Function Gen_FullName(ByRef colDef As tColumnDef, ByVal typeDicts As Object) As String
    Dim lastNames As Variant
    Dim firstNames As Variant
    Dim sepOpt As String
    Dim sepStr As String
    Dim ln As String
    Dim fn As String

    lastNames = typeDicts(DICT_LAST_NAME)
    firstNames = typeDicts(DICT_FIRST_NAME)
    ln = PickRandomFromArray(lastNames)
    fn = PickRandomFromArray(firstNames)

    sepOpt = LCase$(GetOptionString(colDef.ParsedOptions, "sep", "full"))
    Select Case sepOpt
        Case "half": sepStr = " "
        Case "none": sepStr = ""
        Case Else:   sepStr = ChrW(&H3000) ' 全角スペース
    End Select

    Gen_FullName = ln & sepStr & fn
End Function

' 10. 住所
Private Function Gen_Address(ByRef colDef As tColumnDef, ByVal typeDicts As Object) As String
    Dim prefs As Variant
    Dim cities As Variant
    Dim streetOpt As String
    Dim baseAddr As String
    Dim b1 As Long
    Dim b2 As Long
    Dim b3 As Long

    prefs = typeDicts(DICT_PREF)
    cities = typeDicts(DICT_CITY)
    baseAddr = PickRandomFromArray(prefs) & PickRandomFromArray(cities)

    streetOpt = LCase$(GetOptionString(colDef.ParsedOptions, "street", "true"))
    If streetOpt = "true" Then
        b1 = Int(modUtils.RandDouble01() * 9#) + 1
        b2 = Int(modUtils.RandDouble01() * 30#) + 1
        b3 = Int(modUtils.RandDouble01() * 20#) + 1
        Gen_Address = baseAddr & CStr(b1) & "-" & CStr(b2) & "-" & CStr(b3)
    Else
        Gen_Address = baseAddr
    End If
End Function

' 11. 郵便番号
Private Function Gen_ZipCode(ByRef colDef As tColumnDef) As String
    Dim hyphenOpt As String
    Dim z1 As Long
    Dim z2 As Long
    Dim sepStr As String

    hyphenOpt = LCase$(GetOptionString(colDef.ParsedOptions, "hyphen", "true"))
    If hyphenOpt = "true" Then sepStr = "-" Else sepStr = ""

    z1 = Int(modUtils.RandDouble01() * 1000#)
    If z1 > 999 Then z1 = 999
    z2 = Int(modUtils.RandDouble01() * 10000#)
    If z2 > 9999 Then z2 = 9999

    Gen_ZipCode = Format$(z1, "000") & sepStr & Format$(z2, "0000")
End Function

' 12. メールアドレス
Private Function Gen_Email(ByRef colDef As tColumnDef) As String
    Dim prefixOpt As String
    Dim domainOpt As String
    Dim randPart As String
    Dim i As Long
    Dim poolLen As Long
    Dim idx As Long
    Dim lastCh As String

    prefixOpt = GetOptionString(colDef.ParsedOptions, "prefix", "user")
    domainOpt = GetOptionString(colDef.ParsedOptions, "domain", "example.com")

    poolLen = Len(POOL_ALNUM_LOWER)
    randPart = Space$(8)
    For i = 1 To 8
        idx = Int(modUtils.RandDouble01() * CDbl(poolLen)) + 1
        If idx > poolLen Then idx = poolLen
        Mid$(randPart, i, 1) = Mid$(POOL_ALNUM_LOWER, idx, 1)
    Next i

    If Len(prefixOpt) > 0 Then
        lastCh = Right$(prefixOpt, 1)
        If lastCh <> "_" And lastCh <> "-" And lastCh <> "." Then
            prefixOpt = prefixOpt & "_"
        End If
    End If

    Gen_Email = prefixOpt & randPart & "@" & domainOpt
End Function

' 13. 電話番号
Private Function Gen_Phone(ByRef colDef As tColumnDef) As String
    Dim typeOpt As String
    Dim hyphenOpt As String
    Dim head As String
    Dim tailNum As Long
    Dim tailStr As String

    typeOpt = LCase$(GetOptionString(colDef.ParsedOptions, "type", "mobile"))
    hyphenOpt = LCase$(GetOptionString(colDef.ParsedOptions, "hyphen", "true"))

    If typeOpt = "fixed" Then head = "03" Else head = "090"

    tailNum = Int(modUtils.RandDouble01() * 10000#)
    If tailNum > 9999 Then tailNum = 9999
    tailStr = Format$(tailNum, "0000")

    If hyphenOpt = "true" Then
        Gen_Phone = head & "-0000-" & tailStr
    Else
        Gen_Phone = head & "0000" & tailStr
    End If
End Function

' 14. 辞書リスト
Private Function Gen_DictList(ByRef colDef As tColumnDef, ByVal typeDicts As Object) As String
    Dim arr As Variant
    arr = typeDicts(Trim$(colDef.RefValue))
    Gen_DictList = PickRandomFromArray(arr)
End Function

' 1次元配列から1要素をランダム抽出する
Private Function PickRandomFromArray(ByVal arr As Variant) As String
    Dim lb As Long
    Dim ub As Long
    Dim idx As Long

    lb = LBound(arr)
    ub = UBound(arr)
    idx = lb + Int(modUtils.RandDouble01() * CDbl(ub - lb + 1))
    If idx > ub Then idx = ub
    PickRandomFromArray = CStr(arr(idx))
End Function
