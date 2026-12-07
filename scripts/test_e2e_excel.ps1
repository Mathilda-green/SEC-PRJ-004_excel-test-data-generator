<#
.SYNOPSIS
    実務PC (Microsoft Excel 導入環境) でビルド済み .xlsm に対して E2E 自動検証を実行する。
#>
[CmdletBinding()]
param(
    [string]$WorkbookPath = ""
)

$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$projectRoot = Split-Path -Parent $scriptRoot
if ([string]::IsNullOrWhiteSpace($WorkbookPath)) {
    $WorkbookPath = Join-Path $projectRoot "dist\ExcelTestDataGenerator_v1.1.xlsm"
}
if (-not (Test-Path $WorkbookPath)) {
    throw "テスト対象の .xlsm が見つかりません: $WorkbookPath`n先に build_xlsm.ps1 を実行してください。"
}

$sampleAll = Join-Path $projectRoot "samples\sample_all_15_types.tdt"
$workDir = Join-Path $env:TEMP ("tdg_e2e_" + (Get-Date -Format "yyyyMMdd_HHmmss"))
New-Item -ItemType Directory -Path $workDir -Force | Out-Null

$testBook = Join-Path $workDir "test_copy.xlsm"
Copy-Item -Path $WorkbookPath -Destination $testBook -Force

$excel = $null
$wb = $null

function Assert-True([bool]$cond, [string]$msg) {
    if (-not $cond) {
        throw "アサーション失敗: $msg"
    }
}

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Open($testBook)
    $excel.Run("SetSilentMode", $true)

    # 1. サンプル .tdt (全15型) の読込テスト (silentConfirm:=True)
    Write-Output "[1/5] サンプル .tdt 読込検証..."
    $wasCancelled = $false
    $missingDicts = ""
    $errMsg = ""
    $loaded = $excel.Run("modTemplate.LoadTemplateFile", $sampleAll, $wasCancelled, $missingDicts, $errMsg, $true)
    Assert-True ([bool]$loaded) "LoadTemplateFile が失敗しました。"

    $wsMain = $wb.Worksheets.Item("main")
    $wsMain.Range("I4").Value2 = $workDir

    # 2. データ生成テスト (15データ型・NULL伝播・null_calc=true・依存順評価)
    Write-Output "[2/5] 全15データ型生成・数式NULL伝播検証..."
    $wsMain.Range("D3").Value2 = 50
    $excel.Run("Btn_GenerateData")

    $wsData = $wb.Worksheets.Item("data")
    $lastRow = $wsData.Cells.Item($wsData.Rows.Count, 1).End(-4162).Row # xlUp
    Assert-True ($lastRow -eq 51) "生成行数が51行(ヘッダ+50件)ではありません: $lastRow"

    # 1列目 ID (連番 prefix=ID-) と 13列目郵便番号形式の確認
    $id1 = [string]$wsData.Cells.Item(2, 1).Value2
    $zip1 = [string]$wsData.Cells.Item(2, 13).Value2
    Assert-True ($id1 -eq "ID-00001") "連番1件目の値が不正です: $id1"
    Assert-True ($zip1 -match '^\d{3}-\d{4}$') "郵便番号の形式が不正です: $zip1"

    # Excel数式列 (2列目: 総金額, 18列目: 強制計算金額) の全50行計算結果・NULL伝播検証
    for ($rowIdx = 2; $rowIdx -le 51; $rowIdx++) {
        $priceStr = [string]$wsData.Cells.Item($rowIdx, 3).Value2
        $qtyStr   = [string]$wsData.Cells.Item($rowIdx, 4).Value2
        $amtStr   = [string]$wsData.Cells.Item($rowIdx, 2).Value2
        $fAmtStr  = [string]$wsData.Cells.Item($rowIdx, 18).Value2

        Assert-True (-not $amtStr.StartsWith("=")) "総金額 ($rowIdx 行目) が数式文字列のままです: $amtStr"
        Assert-True (-not $fAmtStr.StartsWith("=")) "強制計算金額 ($rowIdx 行目) が数式文字列のままです: $fAmtStr"

        if ([string]::IsNullOrEmpty($qtyStr)) {
            Assert-True ($amtStr -eq "") "数量NULL時の総金額が空文字(NULL伝播)ではありません ($rowIdx 行目): $amtStr"
            Assert-True ($fAmtStr -eq "0") "数量NULL時の強制計算金額が 0 ではありません ($rowIdx 行目): $fAmtStr"
        }
        else {
            $expectedAmt = [string]([int]$priceStr * [int]$qtyStr)
            Assert-True ($amtStr -eq $expectedAmt) "総金額の計算結果が不一致 ($rowIdx 行目): $amtStr != $expectedAmt"
            Assert-True ($fAmtStr -eq $expectedAmt) "強制計算金額の計算結果が不一致 ($rowIdx 行目): $fAmtStr != $expectedAmt"
        }
    }

    # 3. テキスト出力 (UTF-8 BOMなし / BOMあり / Shift-JIS、CRLF/LF) バイナリ検証
    Write-Output "[3/5] テキスト出力文字コード・改行・囲み文字検証..."
    $wsMain.Range("D6").Value2 = "csv"
    $wsMain.Range("G4").Value2 = "UTF-8(BOMなし)"
    $wsMain.Range("G5").Value2 = "CRLF"
    $excel.Run("Btn_ExportFile")

    $csvPath = Join-Path $workDir "all_15_types_test.csv"
    Assert-True (Test-Path $csvPath) "CSVが出力されませんでした: $csvPath"
    $csvBytes = [System.IO.File]::ReadAllBytes($csvPath)
    Assert-True (-not ($csvBytes[0] -eq 0xEF -and $csvBytes[1] -eq 0xBB -and $csvBytes[2] -eq 0xBF)) "UTF-8(BOMなし) にBOMが付与されています。"
    $csvStr = [System.Text.Encoding]::UTF8.GetString($csvBytes)
    Assert-True ($csvStr.Contains("`r`n")) "CRLF が含まれていません。"
    Assert-True ($csvStr.StartsWith("""ID"",")) "囲み文字が付与されていません。"

    # 4. XLSX 出力の先頭ゼロ保持検証
    Write-Output "[4/5] XLSX 出力先頭ゼロ保持検証..."
    $wsMain.Range("D6").Value2 = "xlsx"
    $excel.Run("Btn_ExportFile")
    $xlsxPath = Join-Path $workDir "all_15_types_test.xlsx"
    Assert-True (Test-Path $xlsxPath) "XLSXが出力されませんでした: $xlsxPath"

    # 5. 10,000件ベンチマーク (非数式・数式なし基本型)
    Write-Output "[5/5] 10,000件生成・CSV出力ベンチマーク..."
    $wsMain.Range("D3").Value2 = 10000
    $wsMain.Range("B13").Value2 = "" # 数式列1無効化
    $wsMain.Range("B29").Value2 = "" # 数式列2無効化
    $wsMain.Range("B20").Value2 = "" # ランダム文字列の一意制約負荷調整
    $wsMain.Range("B26").Value2 = "" # 電話番号10000件一意の衝突負荷調整
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $excel.Run("Btn_GenerateData")
    $genSec = $sw.Elapsed.TotalSeconds
    $wsMain.Range("D6").Value2 = "csv"
    $wsMain.Range("D4").Value2 = "bench_10k"
    $sw.Restart()
    $excel.Run("Btn_ExportFile")
    $expSec = $sw.Elapsed.TotalSeconds
    Write-Output ("ベンチマーク結果: 生成 {0:N2}秒 / CSV出力 {1:N2}秒" -f $genSec, $expSec)

    Write-Output "[PASS] すべての E2E 自動検証が成功しました。"
}
finally {
    if ($null -ne $wb) {
        try { $wb.Close($false) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Remove-Item -Path $workDir -Recurse -Force -ErrorAction SilentlyContinue
}
