<#
.SYNOPSIS
  src/TextLint.bas と src/customUI.xml から dist/TextLint.xlam を生成する。

.DESCRIPTION
  Windows + Excel 環境で実行すること。
  事前に Excel の「ファイル > オプション > トラストセンター > トラストセンターの設定 >
  マクロの設定」で「VBAプロジェクトオブジェクトモデルへのアクセスを信頼する」を
  有効にしておく必要がある（VBComponents.Import のため）。

  src/TextLint.bas は UTF-8 で管理しているため、インポート前に Shift_JIS へ
  変換した一時ファイルを作る（そのまま取り込むと日本語が文字化けする）。
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "..\dist\TextLint.xlam")
)

$ErrorActionPreference = "Stop"
$repoRoot = Split-Path $PSScriptRoot -Parent
$basPath = Join-Path $repoRoot "src\TextLint.bas"
$customUiPath = Join-Path $repoRoot "src\customUI.xml"
$distDir = Split-Path $OutputPath -Parent
New-Item -ItemType Directory -Force -Path $distDir | Out-Null
$OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }

# --- .bas を Shift_JIS に変換した一時ファイルを作る ---
$utf8 = [System.Text.UTF8Encoding]::new($false)
$sjis = [System.Text.Encoding]::GetEncoding(932)
$basText = [System.IO.File]::ReadAllText($basPath, $utf8)
$tmpBas = Join-Path ([System.IO.Path]::GetTempPath()) "TextLint_import.bas"
[System.IO.File]::WriteAllText($tmpBas, $basText, $sjis)

$excel = $null
$wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $wb = $excel.Workbooks.Add()

    # 既定の Sheet1 を残しつつモジュールをインポート
    $wb.VBProject.VBComponents.Import($tmpBas) | Out-Null

    # 設定シートを既定値で作成（マクロ側の関数を呼ぶ）
    $excel.Run("'" + $wb.Name + "'!TextLint.EnsureSettingsSheet") | Out-Null

    # アドインとして保存 (xlOpenXMLAddIn = 55)
    $wb.IsAddin = $true
    $wb.SaveAs($OutputPath, 55)
    $wb.Close($false)
    $wb = $null
}
finally {
    if ($wb) { $wb.Close($false) }
    if ($excel) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    Remove-Item $tmpBas -Force -ErrorAction SilentlyContinue
}

# --- customUI.xml を xlam (zip) に埋め込む ---
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($OutputPath, "Update")
try {
    # customUI/customUI.xml を追加
    $entry = $zip.CreateEntry("customUI/customUI.xml")
    $writer = [System.IO.StreamWriter]::new($entry.Open(), $utf8)
    $writer.Write([System.IO.File]::ReadAllText($customUiPath, $utf8))
    $writer.Dispose()

    # [Content_Types].xml に Override を追加
    $ctEntry = $zip.GetEntry("[Content_Types].xml")
    $reader = [System.IO.StreamReader]::new($ctEntry.Open(), $utf8)
    $ct = $reader.ReadToEnd(); $reader.Dispose()
    if ($ct -notmatch "customUI") {
        $override = '<Override PartName="/customUI/customUI.xml" ContentType="application/xml"/>'
        $ct = $ct -replace "</Types>", "$override</Types>"
        $ctEntry.Delete()
        $newEntry = $zip.CreateEntry("[Content_Types].xml")
        $w = [System.IO.StreamWriter]::new($newEntry.Open(), $utf8)
        $w.Write($ct); $w.Dispose()
    }

    # _rels/.rels に customUI への Relationship を追加
    $relsEntry = $zip.GetEntry("_rels/.rels")
    $reader = [System.IO.StreamReader]::new($relsEntry.Open(), $utf8)
    $rels = $reader.ReadToEnd(); $reader.Dispose()
    if ($rels -notmatch "customUI") {
        $rel = '<Relationship Id="rIdTextLintUI" ' +
               'Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" ' +
               'Target="customUI/customUI.xml"/>'
        $rels = $rels -replace "</Relationships>", "$rel</Relationships>"
        $relsEntry.Delete()
        $newEntry = $zip.CreateEntry("_rels/.rels")
        $w = [System.IO.StreamWriter]::new($newEntry.Open(), $utf8)
        $w.Write($rels); $w.Dispose()
    }
}
finally {
    $zip.Dispose()
}

Write-Host "生成しました: $OutputPath"
Write-Host "インストール: このファイルを %APPDATA%\Microsoft\AddIns\ に置き、"
Write-Host "Excelの「ファイル > オプション > アドイン > 設定」で TextLint を有効化してください。"
