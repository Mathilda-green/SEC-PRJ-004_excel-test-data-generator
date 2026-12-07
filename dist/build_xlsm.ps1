<#
.SYNOPSIS
    Excel COM オートメーションを用いて VBA モジュール群からマクロ有効ブック (.xlsm) を自動構築する。
#>
[CmdletBinding()]
param(
    [string]$SourceVbaDir = "",
    [string]$OutputPath = "",
    [switch]$KeepBuilder
)

$ErrorActionPreference = "Stop"

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
if ([string]::IsNullOrWhiteSpace($SourceVbaDir)) {
    $candidate1 = Join-Path $scriptRoot "vba_sjis"
    $candidate2 = Join-Path (Split-Path -Parent $scriptRoot) "dist\vba_sjis"
    if (Test-Path $candidate1) {
        $SourceVbaDir = $candidate1
    }
    elseif (Test-Path $candidate2) {
        $SourceVbaDir = $candidate2
    }
    else {
        throw "Shift-JIS 変換済み VBA フォルダ (vba_sjis) が見つかりません。"
    }
}

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    if (Test-Path (Join-Path $scriptRoot "vba_sjis")) {
        $OutputPath = Join-Path $scriptRoot "ExcelTestDataGenerator_v1.1.xlsm"
    }
    else {
        $distDir = Join-Path (Split-Path -Parent $scriptRoot) "dist"
        if (-not (Test-Path $distDir)) { New-Item -ItemType Directory -Path $distDir -Force | Out-Null }
        $OutputPath = Join-Path $distDir "ExcelTestDataGenerator_v1.1.xlsm"
    }
}

$basFiles = Get-ChildItem -Path $SourceVbaDir -Filter "*.bas" | Sort-Object Name
if ($basFiles.Count -eq 0) {
    throw "インポート対象の .bas ファイルが見つかりません: $SourceVbaDir"
}

$excel = $null
$wb = $null

try {
    Write-Output "Excel を起動しています..."
    try {
        $excel = New-Object -ComObject Excel.Application
    }
    catch {
        throw "Microsoft Excel COM オブジェクトを起動できませんでした。Excel がインストールされているWindows環境で実行してください。"
    }

    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()

    try {
        $vbComps = $wb.VBProject.VBComponents
    }
    catch {
        throw ("VBA プロジェクトへのアクセスが拒否されました。`n" +
               "Excel の [ファイル] > [オプション] > [トラストセンター] > [トラストセンターの設定] > [マクロの設定] で`n" +
               "「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にして再実行してください。`n" +
               "（※設定変更できない場合は、VBE (Alt+F11) から vba_sjis/*.bas を手動インポートし BuildAllSheets を実行してください）")
    }

    foreach ($bas in $basFiles) {
        Write-Output "インポート中: $($bas.Name)"
        [void]$vbComps.Import($bas.FullName)
    }

    Write-Output "シート・UI・標準辞書を構築中 (BuildAllSheets)..."
    $excel.Run("BuildAllSheets")

    if (-not $KeepBuilder) {
        $builderComp = $vbComps.Item("modBookBuilder")
        if ($null -ne $builderComp) {
            $vbComps.Remove($builderComp)
            Write-Output "構築専用モジュール modBookBuilder を除外しました。"
        }
    }

    if (Test-Path $OutputPath) {
        Remove-Item -Path $OutputPath -Force
    }

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($OutputPath, 52)
    Write-Output "生成完了: $OutputPath"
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
}
