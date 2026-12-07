<#
.SYNOPSIS
    VBA正本ソース (UTF-8) を Shift-JIS (CP932) + CRLF へ変換し、dist/ 配布物一式を同期生成する。
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectRoot = Split-Path -Parent $scriptRoot
$srcVbaDir = Join-Path $projectRoot "src\vba"
$srcDictPath = Join-Path $projectRoot "src\dicts\standard_dictionaries.tsv"
$samplesDir = Join-Path $projectRoot "samples"
$distDir = Join-Path $projectRoot "dist"
$distVbaDir = Join-Path $distDir "vba_sjis"
$distSamplesDir = Join-Path $distDir "samples"

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$cp932Strict = [System.Text.Encoding]::GetEncoding(
    932,
    [System.Text.EncoderFallback]::ExceptionFallback,
    [System.Text.DecoderFallback]::ExceptionFallback
)

# 出力ディレクトリ整備
foreach ($d in @($distDir, $distVbaDir, $distSamplesDir)) {
    if (-not (Test-Path $d)) {
        New-Item -ItemType Directory -Path $d -Force | Out-Null
    }
}

# 1. src/vba/*.bas を厳格 CP932 + CRLF へ変換して dist/vba_sjis/ へ出力
$basFiles = Get-ChildItem -Path $srcVbaDir -Filter "*.bas" | Sort-Object Name
if ($basFiles.Count -eq 0) {
    throw "VBAソースファイルが見つかりません: $srcVbaDir"
}

Get-ChildItem -Path $distVbaDir -Filter "*.bas" -ErrorAction SilentlyContinue | Remove-Item -Force

foreach ($file in $basFiles) {
    $utf8Text = [System.IO.File]::ReadAllText($file.FullName, $utf8NoBom)
    # 改行を一旦 LF に揃えてから CRLF へ統一
    $crlfText = ($utf8Text -replace "`r`n", "`n" -replace "`r", "`n") -replace "`n", "`r`n"

    try {
        $sjisBytes = $cp932Strict.GetBytes($crlfText)
    }
    catch {
        throw "CP932 (Shift-JIS) で表現できない文字が含まれています: $($file.Name) ($($_.Exception.Message))"
    }

    $outPath = Join-Path $distVbaDir $file.Name
    [System.IO.File]::WriteAllBytes($outPath, $sjisBytes)
    Write-Output "[CP932変換OK] $($file.Name) ($($sjisBytes.Length) bytes)"
}

# 2. standard_dictionaries.tsv と samples/*.tdt の改行を LF (UTF-8 BOMなし) へ正規化・dist同期
if (Test-Path $srcDictPath) {
    $dictText = [System.IO.File]::ReadAllText($srcDictPath, $utf8NoBom)
    $dictLf = ($dictText -replace "`r`n", "`n" -replace "`r", "`n")
    [System.IO.File]::WriteAllText($srcDictPath, $dictLf, $utf8NoBom)
}

Get-ChildItem -Path $distSamplesDir -Filter "*.tdt" -ErrorAction SilentlyContinue | Remove-Item -Force
$tdtFiles = Get-ChildItem -Path $samplesDir -Filter "*.tdt" -ErrorAction SilentlyContinue | Sort-Object Name
foreach ($tdt in $tdtFiles) {
    $tdtText = [System.IO.File]::ReadAllText($tdt.FullName, $utf8NoBom)
    $tdtLf = ($tdtText -replace "`r`n", "`n" -replace "`r", "`n")
    [System.IO.File]::WriteAllText($tdt.FullName, $tdtLf, $utf8NoBom)
    [System.IO.File]::WriteAllText((Join-Path $distSamplesDir $tdt.Name), $tdtLf, $utf8NoBom)
    Write-Output "[サンプル同期OK] $($tdt.Name)"
}

# 3. 配布用ビルドスクリプト・バッチ・手順書・操作マニュアルを dist/ へ同期
$manualSrc = Join-Path $projectRoot "docs\user_manual.html"
$manualDst = Join-Path $distDir "操作マニュアル.html"
if (Test-Path $manualSrc) {
    $manualText = [System.IO.File]::ReadAllText($manualSrc, $utf8NoBom)
    [System.IO.File]::WriteAllText($manualDst, $manualText, $utf8NoBom)
    Write-Output "[マニュアル同期OK] 操作マニュアル.html"
}

$buildScriptSrc = Join-Path $scriptRoot "build_xlsm.ps1"
$buildScriptDst = Join-Path $distDir "build_xlsm.ps1"
if (Test-Path $buildScriptSrc) {
    $psText = [System.IO.File]::ReadAllText($buildScriptSrc, $utf8Bom)
    $psCrlf = ($psText -replace "`r`n", "`n" -replace "`r", "`n") -replace "`n", "`r`n"
    [System.IO.File]::WriteAllText($buildScriptDst, $psCrlf, $utf8Bom)
}

$batLines = @(
    "@echo off",
    "chcp 932 > nul",
    "cd /d ""%~dp0""",
    "echo Excelテストデータ自動生成ツール (v1.1) をビルドします...",
    "powershell -NoProfile -ExecutionPolicy Bypass -File "".\build_xlsm.ps1""",
    "if errorlevel 1 (",
    "    echo.",
    "    echo ビルドが中断されました。上のエラー内容をご確認ください。",
    "    pause",
    "    exit /b 1",
    ")",
    "echo.",
    "echo ビルドが完了しました。",
    "pause"
)
$batText = ($batLines -join "`r`n") + "`r`n"
[System.IO.File]::WriteAllBytes((Join-Path $distDir "build_xlsm.bat"), $cp932Strict.GetBytes($batText))

$readmeLines = @(
    "======================================================================",
    " Excelテストデータ自動生成ツール v1.1 - 実務PC導入手順",
    "======================================================================",
    "",
    "【方法1：自動ビルド（推奨）】",
    "1. Excel を開き、以下を有効にして一度閉じてください。",
    "   [ファイル] > [オプション] > [トラストセンター] > [トラストセンターの設定]",
    "   > [マクロの設定] > 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」にチェック",
    "2. 本フォルダの「build_xlsm.bat」をダブルクリックして実行します。",
    "3. 同じフォルダに「ExcelTestDataGenerator_v1.1.xlsm」が生成されます。",
    "   （ビルド完了後、上記チェックは外してもツールは動作します）",
    "",
    "【方法2：手動インポート（トラストセンター設定を変更できない場合）】",
    "1. Excel で新規ブックを開き、「Excel マクロ有効ブック (*.xlsm)」として保存します。",
    "2. Alt + F11 で VBA エディタを開きます。",
    "3. 「vba_sjis」フォルダ内の全10個の .bas ファイルを標準モジュール領域へ",
    "   ドラッグ＆ドロップでインポートします。",
    "4. 「modBookBuilder」内の「BuildAllSheets」にカーソルを置いて F5 キーで実行します。",
    "5. 4シート（main / type / data / 使い方）・ボタン・辞書が自動生成されたら保存して完了です。",
    "",
    "【新人向け操作マニュアル・配布物】",
    "・利用者へ配布する際は「ExcelTestDataGenerator_v1.1.xlsm」と",
    "  「操作マニュアル.html」（ブラウザで閲覧・PDF印刷対応）をセットでお渡しください。",
    "・ブック内の「使い方」シートにもクイックガイドが同梱されています。",
    "",
    "【サンプルテンプレート】",
    "「samples」フォルダ内の .tdt ファイルを [定義読込] ボタンから読み込むと",
    "すぐに全15データ型や受注テストデータのサンプルを試せます。"
)
$readmeText = ($readmeLines -join "`r`n") + "`r`n"
[System.IO.File]::WriteAllText((Join-Path $distDir "README_実務PC導入手順.txt"), $readmeText, $utf8Bom)

Write-Output "Shift-JIS 変換および dist/ 同期が完了しました。($($basFiles.Count) モジュール)"
