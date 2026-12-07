<#
.SYNOPSIS
    Excel不要で実行できる VBAモジュール・辞書・テンプレート・スクリプトの決定論的静的検証スクリプト。
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectRoot = Split-Path -Parent $scriptRoot
$srcVbaDir = Join-Path $projectRoot "src\vba"
$distVbaDir = Join-Path $projectRoot "dist\vba_sjis"
$dictPath = Join-Path $projectRoot "src\dicts\standard_dictionaries.tsv"
$samplesDir = Join-Path $projectRoot "samples"

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$cp932Strict = [System.Text.Encoding]::GetEncoding(
    932,
    [System.Text.EncoderFallback]::ExceptionFallback,
    [System.Text.DecoderFallback]::ExceptionFallback
)

$failures = New-Object System.Collections.Generic.List[string]
function Add-Failure([string]$msg) {
    $failures.Add($msg)
}

Write-Output "=== 1. VBAモジュール構成・規約・CP932互換チェック ==="
$expectedModules = @(
    "modConst",
    "modUtils",
    "modTypeDict",
    "modDataTypeLogic",
    "modValidator",
    "modGenerator",
    "modExporter",
    "modTemplate",
    "modMain",
    "modBookBuilder"
)

foreach ($modName in $expectedModules) {
    $srcFile = Join-Path $srcVbaDir "$modName.bas"
    $distFile = Join-Path $distVbaDir "$modName.bas"
    if (-not (Test-Path $srcFile)) {
        Add-Failure "正本VBAファイルが不足しています: $srcFile"
        continue
    }
    if (-not (Test-Path $distFile)) {
        Add-Failure "CP932変換済みVBAファイルが不足しています: $distFile"
    }

    $rawBytes = [System.IO.File]::ReadAllBytes($srcFile)
    if ($rawBytes.Length -ge 3 -and $rawBytes[0] -eq 0xEF -and $rawBytes[1] -eq 0xBB -and $rawBytes[2] -eq 0xBF) {
        Add-Failure "${modName}.bas (src): UTF-8 BOM が含まれています。"
    }

    $text = $utf8NoBom.GetString($rawBytes)
    $lines = ($text -replace "`r`n", "`n" -replace "`r", "`n") -split "`n"

    if ($lines.Count -lt 2 -or $lines[0] -ne "Attribute VB_Name = ""$modName""") {
        Add-Failure "${modName}.bas: 1行目が Attribute VB_Name = ""$modName"" ではありません。"
    }
    if ($lines.Count -lt 2 -or $lines[1] -ne "Option Explicit") {
        Add-Failure "${modName}.bas: 2行目が Option Explicit ではありません。"
    }

    # CP932 厳格変換チェック & dist一致チェック
    try {
        $crlfText = ($text -replace "`r`n", "`n" -replace "`r", "`n") -replace "`n", "`r`n"
        $expectedSjis = $cp932Strict.GetBytes($crlfText)
        if (Test-Path $distFile) {
            $actualSjis = [System.IO.File]::ReadAllBytes($distFile)
            if ([System.Convert]::ToBase64String($expectedSjis) -ne [System.Convert]::ToBase64String($actualSjis)) {
                Add-Failure "${modName}.bas: dist/vba_sjis の内容が src/vba と一致しません。convert_vba_sjis.ps1 を再実行してください。"
            }
        }
    }
    catch {
        Add-Failure "${modName}.bas: CP932 (Shift-JIS) 非対応文字が含まれています ($($_.Exception.Message))"
    }

    # 禁止パターン検査 (Win32 API / 参照設定依存 / UDT・配列のByVal渡し)
    $lineNo = 0
    $contCount = 0
    $procDepth = 0
    $selectDepth = 0
    $withDepth = 0

    foreach ($line in $lines) {
        $lineNo++
        if ($line.Length -gt 450) {
            Add-Failure "${modName}.bas:$lineNo 行長が450文字を超えています ($($line.Length)文字)。"
        }
        if ($line -match ' _\s*$') {
            $contCount++
            if ($contCount -gt 10) {
                Add-Failure "${modName}.bas:$lineNo 連続行継続が10回を超えています。"
            }
        }
        else {
            $contCount = 0
        }

        $codePart = ($line -replace "'[^""]*$", "").Trim()
        if ($codePart -match '^(Public |Private )?Declare\s+') {
            Add-Failure "${modName}.bas:$lineNo Win32 API Declare 文の使用は禁止されています。"
        }
        if ($codePart -match '\bmso[A-Z][A-Za-z0-9_]+\b') {
            Add-Failure "${modName}.bas:$lineNo Office参照設定依存の mso* 定数が使われています。"
        }
        if ($codePart -match '\bAs\s+(New\s+)?(Scripting\.|ADODB\.|IWshRuntimeLibrary\.)') {
            Add-Failure "${modName}.bas:$lineNo Early Binding 型指定が使われています。Object + CreateObject を使用してください。"
        }
        if ($codePart -match 'ByVal\s+[A-Za-z0-9_]+\s+As\s+(tAppConfig|tColumnDef)\b' -or
            $codePart -match 'ByVal\s+[A-Za-z0-9_]+\(\)') {
            Add-Failure "${modName}.bas:$lineNo UDT または配列引数に ByVal は使えません (ByRef を指定してください)。"
        }
        if ($codePart -match 'NumberFormatLocal\s*=\s*"General"') {
            Add-Failure "${modName}.bas:$lineNo 日本語版Excelでエラー1004となるため NumberFormatLocal = ""General"" は禁止です (NumberFormat を使用してください)。"
        }

        # ブロック対応チェック
        if ($codePart -match '^(Public |Private )?(Sub|Function)\s+') { $procDepth++ }
        elseif ($codePart -match '^End (Sub|Function)\b') { $procDepth-- }
        if ($codePart -match '^Select Case\b') { $selectDepth++ }
        elseif ($codePart -match '^End Select\b') { $selectDepth-- }
        if ($codePart -match '^With\b') { $withDepth++ }
        elseif ($codePart -match '^End With\b') { $withDepth-- }
    }

    if ($procDepth -ne 0) { Add-Failure "${modName}.bas: Sub/Function と End Sub/Function の数が一致しません ($procDepth)。" }
    if ($selectDepth -ne 0) { Add-Failure "${modName}.bas: Select Case と End Select の数が一致しません ($selectDepth)。" }
    if ($withDepth -ne 0) { Add-Failure "${modName}.bas: With と End With の数が一致しません ($withDepth)。" }

    # .Formula への String() 配列代入禁止チェック (Excelが文字列として扱うバグの防止)
    $formulaMatches = [regex]::Matches($text, '\.Formula\s*=\s*([A-Za-z0-9_]+)')
    foreach ($fm in $formulaMatches) {
        $varName = $fm.Groups[1].Value
        if ($text -match "Dim\s+$([regex]::Escape($varName))\(\)\s+As\s+String\b") {
            Add-Failure "${modName}.bas: .Formula = $varName に String() 配列が使われています。数式評価のため Variant() を使用してください。"
        }
    }

    # 全モジュール横断: エラーハンドラ直後に Err 退避なしで On Error Resume Next / EndAppProcess が来ないこと
    if ($text -match '(ErrHandler|ErrCleanup|ErrWrite):\s*\r?\n\s*(On Error Resume Next|Call EndAppProcess|EndAppProcess)') {
        Add-Failure "${modName}.bas: エラーハンドラ直後に Err 退避なしのクリーンアップ処理があります。"
    }
}

Write-Output "=== 2. UIハンドラ例外保護・15データ型整合チェック ==="
$mainText = [System.IO.File]::ReadAllText((Join-Path $srcVbaDir "modMain.bas"), $utf8NoBom)
foreach ($btnName in @("Btn_BrowseFolder", "Btn_GenerateData", "Btn_ExportFile", "Btn_SaveTemplate", "Btn_LoadTemplate", "Btn_ClearDefinitions")) {
    if ($mainText -notmatch "Public Sub $btnName\(\)[\s\S]*?On Error GoTo ErrHandler[\s\S]*?End Sub") {
        Add-Failure "modMain.bas: $btnName に On Error GoTo ErrHandler が実装されていません。"
    }
    if ($btnName -ne "Btn_BrowseFolder") {
        if ($mainText -notmatch "Public Sub $btnName\(\)[\s\S]*?EndAppProcess[\s\S]*?ErrHandler:[\s\S]*?EndAppProcess") {
            Add-Failure "modMain.bas: $btnName の通常終了・異常終了双方に EndAppProcess 復元がありません。"
        }
        if ($mainText -notmatch "Public Sub $btnName\(\)[\s\S]*?ErrHandler:\s*\r?\n\s*errNum = Err\.Number[\s\S]*?Call EndAppProcess") {
            Add-Failure "modMain.bas: $btnName の ErrHandler で EndAppProcess 呼び出し前に Err.Number 退避がありません。"
        }
    }
}

$constText = [System.IO.File]::ReadAllText((Join-Path $srcVbaDir "modConst.bas"), $utf8NoBom)
$logicText = [System.IO.File]::ReadAllText((Join-Path $srcVbaDir "modDataTypeLogic.bas"), $utf8NoBom)
$builderText = [System.IO.File]::ReadAllText((Join-Path $srcVbaDir "modBookBuilder.bas"), $utf8NoBom)

$typeNames = @("連番", "整数", "小数", "真偽値", "日付", "時刻", "ランダム文字列", "固定値", "氏名", "住所", "郵便番号", "メールアドレス", "電話番号", "辞書リスト", "Excel数式")
foreach ($tn in $typeNames) {
    if ($constText -notmatch [regex]::Escape("""$tn""")) {
        Add-Failure "modConst.bas: データ型定数「$tn」が見つかりません。"
    }
}
if ($constText -notmatch 'SHEET_MANUAL\s+As\s+String\s*=\s*"使い方"') {
    Add-Failure "modConst.bas: SHEET_MANUAL 定数が見つかりません。"
}
if ($builderText -notmatch 'Private Sub BuildManualSheet\(' -or $builderText -notmatch 'SHEET_MANUAL') {
    Add-Failure "modBookBuilder.bas: 使い方シート構築 (BuildManualSheet / SHEET_MANUAL) が見つかりません。"
}

Write-Output "=== 3. 標準辞書マスタ (TSV) と modBookBuilder 埋め込み辞書の完全一致チェック ==="
if (-not (Test-Path $dictPath)) {
    Add-Failure "標準辞書TSVが見つかりません: $dictPath"
}
else {
    $dictBytes = [System.IO.File]::ReadAllBytes($dictPath)
    if ($dictBytes.Length -ge 3 -and $dictBytes[0] -eq 0xEF -and $dictBytes[1] -eq 0xBB -and $dictBytes[2] -eq 0xBF) {
        Add-Failure "standard_dictionaries.tsv: UTF-8 BOM が含まれています。"
    }
    $dictRaw = $utf8NoBom.GetString($dictBytes)
    if ($dictRaw.Contains("`r")) {
        Add-Failure "standard_dictionaries.tsv: CR が含まれています (LF のみ許可)。"
    }
    $dictLines = ($dictRaw.TrimEnd("`n")) -split "`n"
    $expectedCounts = @(100, 100, 47, 100, 30)
    $expectedNames = @("姓", "名", "住所_都道府県", "住所_市区町村", "建物名")
    $tsvDicts = @(@(), @(), @(), @(), @())

    $hdr = $dictLines[0] -split "`t"
    for ($c = 0; $c -lt 5; $c++) {
        if ($hdr[$c] -ne $expectedNames[$c]) {
            Add-Failure "standard_dictionaries.tsv: 列$($c+1) 見出しが '$($expectedNames[$c])' ではありません ('$($hdr[$c])')。"
        }
    }
    for ($r = 2; $r -lt $dictLines.Count; $r++) {
        $cols = $dictLines[$r] -split "`t", 5
        for ($c = 0; $c -lt 5; $c++) {
            $v = if ($c -lt $cols.Count) { $cols[$c].Trim() } else { "" }
            if ($v.Length -gt 0) {
                $tsvDicts[$c] += $v
            }
        }
    }
    for ($c = 0; $c -lt 5; $c++) {
        if ($tsvDicts[$c].Count -ne $expectedCounts[$c]) {
            Add-Failure "standard_dictionaries.tsv: '$($expectedNames[$c])' の件数が $($expectedCounts[$c]) 件ではなく $($tsvDicts[$c].Count) 件です。"
        }
        $uniqCount = ($tsvDicts[$c] | Select-Object -Unique).Count
        if ($uniqCount -ne $tsvDicts[$c].Count) {
            Add-Failure "standard_dictionaries.tsv: '$($expectedNames[$c])' に重複値があります。"
        }
    }

    # modBookBuilder.bas の各 PopulateDict* サブルーチンから文字列を抽出し比較
    $subMap = @(
        @{ Sub = "PopulateDictLastNames";   Col = 0 },
        @{ Sub = "PopulateDictFirstNames";  Col = 1 },
        @{ Sub = "PopulateDictPrefectures"; Col = 2 },
        @{ Sub = "PopulateDictCities";      Col = 3 },
        @{ Sub = "PopulateDictBuildings";   Col = 4 }
    )
    foreach ($entry in $subMap) {
        if ($builderText -match "Private Sub $($entry.Sub)\([\s\S]*?End Sub") {
            $subBody = $Matches[0]
            $chunks = [regex]::Matches($subBody, 's = (?:s & )?"([^"]+)"')
            $joined = (($chunks | ForEach-Object { $_.Groups[1].Value }) -join "")
            $vbaItems = $joined -split '\|'
            $tsvJoined = ($tsvDicts[$entry.Col] -join "|")
            if ($joined -ne $tsvJoined) {
                Add-Failure "modBookBuilder.bas ($($entry.Sub)): 埋め込み辞書内容が standard_dictionaries.tsv と一致しません ($($vbaItems.Count)件 vs $($tsvDicts[$entry.Col].Count)件)。"
            }
        }
        else {
            Add-Failure "modBookBuilder.bas: $($entry.Sub) が見つかりません。"
        }
    }
}

Write-Output "=== 4. サンプル .tdt テンプレート検証 ==="
$tdtFiles = Get-ChildItem -Path $samplesDir -Filter "*.tdt"
if ($tdtFiles.Count -lt 2) {
    Add-Failure "samples/ 内の .tdt サンプルファイルが2件未満です。"
}
foreach ($tdt in $tdtFiles) {
    $b = [System.IO.File]::ReadAllBytes($tdt.FullName)
    if ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) {
        Add-Failure "$($tdt.Name): UTF-8 BOM が含まれています。"
    }
    $t = $utf8NoBom.GetString($b)
    if ($t.Contains("`r")) {
        Add-Failure "$($tdt.Name): CR が含まれています (LF 固定)。"
    }
    foreach ($sec in @("[META]", "[SETTINGS]", "[COLUMNS]", "[CUSTOM_TYPES]")) {
        if (-not $t.Contains($sec)) {
            Add-Failure "$($tdt.Name): 必須セクション $sec がありません。"
        }
    }
    $tdtLines = ($t.TrimEnd("`n")) -split "`n"
    $inCols = $false
    $colHdrSeen = $false
    foreach ($ln in $tdtLines) {
        if ($ln -eq "[COLUMNS]") { $inCols = $true; continue }
        if ($inCols -and $ln.StartsWith("[")) { $inCols = $false; continue }
        if ($inCols -and $ln.Trim().Length -gt 0) {
            $parts = $ln -split "`t", -1
            if ($parts.Count -ne 12) {
                Add-Failure "$($tdt.Name): [COLUMNS] 行の列数が12ではありません ($($parts.Count)列): $ln"
            }
            $colHdrSeen = $true
        }
    }
    if (-not $colHdrSeen) {
        Add-Failure "$($tdt.Name): [COLUMNS] 内にデータがありません。"
    }
}

Write-Output "=== 5. PowerShell スクリプト構文チェック ==="
$psFiles = Get-ChildItem -Path $scriptRoot -Filter "*.ps1"
foreach ($ps in $psFiles) {
    $parseErrors = $null
    $tokens = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($ps.FullName, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors.Count -gt 0) {
        foreach ($pe in $parseErrors) {
            Add-Failure "$($ps.Name):$($pe.Extent.StartLineNumber) 構文エラー: $($pe.Message)"
        }
    }
}

Write-Output "=== 6. 配布用操作マニュアル (HTML) 検証 ==="
$manualSrc = Join-Path $projectRoot "docs\user_manual.html"
$manualDist = Join-Path $projectRoot "dist\操作マニュアル.html"
if (-not (Test-Path $manualSrc)) {
    Add-Failure "操作マニュアルHTMLが見つかりません: $manualSrc"
}
else {
    $htmlText = [System.IO.File]::ReadAllText($manualSrc, $utf8NoBom)
    if ($htmlText -match '(?i)(src|href)\s*=\s*["'']https?://') {
        Add-Failure "docs/user_manual.html: スタンドアロン要件に反する外部HTTP(S)参照が含まれています。"
    }
    if (-not (Test-Path $manualDist)) {
        Add-Failure "dist/操作マニュアル.html が未生成です。convert_vba_sjis.ps1 を実行してください。"
    }
    else {
        $distHtmlText = [System.IO.File]::ReadAllText($manualDist, $utf8NoBom)
        if ($htmlText -ne $distHtmlText) {
            Add-Failure "dist/操作マニュアル.html が docs/user_manual.html と一致しません。convert_vba_sjis.ps1 を再実行してください。"
        }
    }
}

Write-Output ""
if ($failures.Count -gt 0) {
    Write-Output "[FAIL] $($failures.Count) 件の問題が検出されました:"
    foreach ($f in $failures) {
        Write-Output "  - $f"
    }
    exit 1
}
else {
    Write-Output "[PASS] 全チェック項目（VBA 10モジュール / CP932互換 / 標準辞書377件一致 / .tdtサンプル / PS構文 / 配布HTMLマニュアル）が正常終了しました。"
    exit 0
}
