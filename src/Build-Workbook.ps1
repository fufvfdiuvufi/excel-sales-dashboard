<#
.SYNOPSIS
  売上・経費自動集計ツール (xlsx) を生成する。
.DESCRIPTION
  デスクトップ版 Excel を自動操作して dist/ に次の 2 ファイルを出力する。
    売上経費集計ツール_サンプル入り.xlsx … 架空データ入り (動作確認・デモ用)
    売上経費集計ツール.xlsx             … 空の状態 (実運用用)
#>
[CmdletBinding()]
param([string]$OutDir = (Join-Path (Split-Path $PSScriptRoot -Parent) 'dist'))

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
Get-ChildItem (Join-Path $PSScriptRoot 'modules') -Filter *.ps1 | Sort-Object Name | ForEach-Object { . $_.FullName }

$cats = @(
    @('仕入高', '商品、材料の仕入れ'), @('外注費', '制作協力、業務委託'), @('地代家賃', '事務所家賃、駐車場'), @('広告宣伝費', 'Web広告、チラシ'),
    @('通信費', '電話、インターネット、クラウド'), @('旅費交通費', '電車、バス、宿泊'), @('消耗品費', '事務用品、少額の備品'),
    @('水道光熱費', '電気、ガス、水道'), @('接待交際費', '打ち合わせの飲食、贈答'), @('支払手数料', '振込手数料、決済手数料'), @('雑費', 'ほかに当てはまらないもの')
)
$samples = Join-Path $root 'samples'
$variants = @(
    @{
        File = '売上経費集計ツール_サンプル入り.xlsx'; Company = 'サンプル商店（架空）'; StartFY = 2024; StartMonth = 1; FY = 2026; Cats = $cats
        Clients = @('サンプル商事', 'テスト製作所', '見本フーズ', '架空デザイン事務所', 'ダミー不動産', '例題ソフトウェア', 'モデル書店', '仮想トラベル') | ForEach-Object { , @($_, '架空の取引先') }
        SalesCsv = Join-Path $samples 'sales_sample.csv'; ExpenseCsv = Join-Path $samples 'expenses_sample.csv'
    }
    @{
        File = '売上経費集計ツール.xlsx'; Company = ''; StartFY = 2026; StartMonth = 1; FY = 2026; Cats = $cats
        Clients = @(, @('（例）サンプル商事', '例です。上書きして使ってください')); SalesCsv = $null; ExpenseCsv = $null
    }
)

New-Item -ItemType Directory -Force $OutDir | Out-Null
# 保存先のパスがファイル内に記録されるため、個人名を含まない一時フォルダーで生成する
$work = Join-Path ([IO.Path]::GetPathRoot($root)) ('temp\xlsx-build-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $work | Out-Null

$xl = Start-Excel
try {
    foreach ($o in $variants) {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $wb = $xl.Workbooks.Add(-4167)
        Set-VirtualPrinter $xl
        $xl.Calculation = -4135
        $names = @($Sheets.Values)
        while ($wb.Worksheets.Count -lt $names.Count) { [void]$wb.Worksheets.Add($Missing, $wb.Worksheets.Item($wb.Worksheets.Count)) }
        for ($i = 0; $i -lt $names.Count; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }

        Register-Names $wb
        foreach ($step in 'Build-Config', 'Build-Masters', 'Build-Inputs', 'Build-Calc', 'Build-Reports', 'Build-Csv', 'Build-Dashboard', 'Build-Manual') {
            if (Get-Command $step -ErrorAction SilentlyContinue) { & $step $wb $o; Write-Verbose "$step $($sw.Elapsed.TotalSeconds)" }
        }

        # タブの色、計算シートの非表示、開いたときの位置
        foreach ($k in $Sheets.Keys) {
            $tab = switch -Regex ($k) { 'Sales|Expense|Csv' { 'E0B84C' } 'Clients|Cats|Config' { '8A9BB5' } 'Manual' { '5FA58A' } default { $Theme.Navy } }
            $wb.Worksheets.Item($Sheets[$k]).Tab.Color = ConvertTo-XlColor $tab
        }
        Protect-Sheet $wb.Worksheets.Item($Sheets.Calc)
        $wb.Worksheets.Item($Sheets.Calc).Visible = 0
        $xl.Calculation = -4105
        $xl.CalculateFull()
        foreach ($n in $names[($names.Count - 2)..0]) { $s = $wb.Worksheets.Item($n); $s.Activate(); $xl.ActiveWindow.ScrollRow = 1; $xl.ActiveWindow.ScrollColumn = 1 }

        $wb.Title = '売上・経費自動集計ツール'
        $tmp = Join-Path $work $o.File
        $wb.SaveAs($tmp, 51)
        $wb.Close($false)
        Clear-Metadata $tmp
        Copy-Item $tmp (Join-Path $OutDir $o.File) -Force
        Write-Host ('{0}: {1:N0} KB / {2:N1} 秒' -f $o.File, ((Get-Item $tmp).Length / 1KB), $sw.Elapsed.TotalSeconds)
    }
}
finally {
    Stop-Excel $xl
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
