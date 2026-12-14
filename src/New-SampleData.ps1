<#
.SYNOPSIS
  ポートフォリオ用の架空サンプル CSV を生成する。
.DESCRIPTION
  乱数シードを固定しているため、何度実行しても同じ内容になる。
  登場する取引先・支払先はすべて架空で、実在の企業・個人とは関係がない。
#>
[CmdletBinding()]
param([string]$OutDir = (Join-Path (Split-Path $PSScriptRoot -Parent) 'samples'))

$ErrorActionPreference = 'Stop'
$rng = New-Object System.Random 20240101

# 取引先ごとの案件内容・金額帯・1 か月に発生する確率
$clients = @(
    @{ Name = 'サンプル商事';       Work = '業務システム保守';   Min = 180; Max = 220; Rate = 1.00 }
    @{ Name = 'テスト製作所';       Work = '生産管理ツール開発'; Min = 260; Max = 460; Rate = 0.95 }
    @{ Name = '見本フーズ';         Work = 'ECサイト運用';       Min = 120; Max = 180; Rate = 1.00 }
    @{ Name = '架空デザイン事務所'; Work = 'Webサイト制作';      Min = 180; Max = 380; Rate = 0.75 }
    @{ Name = 'ダミー不動産';       Work = '物件管理表の自動化'; Min = 80;  Max = 240; Rate = 0.70 }
    @{ Name = '例題ソフトウェア';   Work = '開発支援';           Min = 160; Max = 320; Rate = 0.80 }
    @{ Name = 'モデル書店';         Work = '在庫集計ツール改修'; Min = 60;  Max = 130; Rate = 0.65 }
    @{ Name = '仮想トラベル';       Work = '予約データ集計';     Min = 60;  Max = 160; Rate = 0.60 }
)

$categories = @(
    @{ Name = '外注費';     Item = 'サンプル外注先 制作協力'; Min = 120; Max = 300; Times = 2 }
    @{ Name = '地代家賃';   Item = '事務所家賃';               Min = 120; Max = 120; Times = 1 }
    @{ Name = '広告宣伝費'; Item = 'Web広告';                  Min = 30;  Max = 90;  Times = 1 }
    @{ Name = '通信費';     Item = '回線・クラウド利用料';     Min = 18;  Max = 32;  Times = 2 }
    @{ Name = '旅費交通費'; Item = '客先訪問 交通費';          Min = 3;   Max = 28;  Times = 3 }
    @{ Name = '消耗品費';   Item = '事務用品';                 Min = 2;   Max = 35;  Times = 2 }
    @{ Name = '水道光熱費'; Item = '電気料金';                 Min = 9;   Max = 22;  Times = 1 }
    @{ Name = '接待交際費'; Item = '打ち合わせ 飲食代';        Min = 5;   Max = 30;  Times = 1 }
    @{ Name = '支払手数料'; Item = '振込手数料';               Min = 1;   Max = 4;   Times = 1 }
)

function New-Amount([int]$minK, [int]$maxK, [double]$factor) {
    # 千円単位の範囲から 100 円単位の金額を作る
    [long]([math]::Round($rng.Next($minK * 10, $maxK * 10 + 1) * $factor) * 100)
}

$sales = New-Object System.Collections.Generic.List[object]
$expenses = New-Object System.Collections.Generic.List[object]

# 2024 年 1 月から 2026 年 11 月まで (2026 年度は期中の状態を再現する)
for ($i = 0; $i -lt 35; $i++) {
    $first = (Get-Date -Year 2024 -Month 1 -Day 1).Date.AddMonths($i)
    $days = [datetime]::DaysInMonth($first.Year, $first.Month)
    $growth = 1 + 0.008 * $i
    $season = @(0.92, 0.95, 1.18, 0.97, 0.94, 1.02, 1.0, 0.86, 1.08, 1.03, 1.06, 1.2)[$first.Month - 1]

    foreach ($c in $clients) {
        if ($rng.NextDouble() -gt $c.Rate) { continue }
        $sales.Add([pscustomobject]@{
            Date = $first.AddDays($rng.Next(0, $days)); Key = $c.Name
            Text = ('{0}（{1}月分）' -f $c.Work, $first.Month)
            Amount = New-Amount $c.Min $c.Max ($growth * $season); Note = ''
        })
    }
    foreach ($c in $categories) {
        for ($n = 1; $n -le $c.Times; $n++) {
            $fixed = $c.Min -eq $c.Max
            $factor = if ($fixed) { 1.0 } else { 1 + 0.004 * $i }
            $text = if ($c.Times -gt 1) { '{0} {1}' -f $c.Item, $n } else { $c.Item }
            $day = if ($fixed) { $days - 1 } else { $rng.Next(0, $days) }
            $expenses.Add([pscustomobject]@{
                Date = $first.AddDays($day); Key = $c.Name; Text = $text
                Amount = New-Amount $c.Min $c.Max $factor; Note = ''
            })
        }
    }
}

# Excel でダブルクリックして開いても文字化けしないよう BOM 付き UTF-8 で書く
$utf8Bom = New-Object System.Text.UTF8Encoding $true
$sjis = [System.Text.Encoding]::GetEncoding(932)

function Write-Csv($rows, [string]$keyHeader, [string]$name) {
    $lines = @("日付,$keyHeader,内容,金額,備考")
    $lines += $rows | Sort-Object Date, Key, Text | ForEach-Object {
        '{0:yyyy/MM/dd},{1},{2},{3},{4}' -f $_.Date, $_.Key, $_.Text, $_.Amount, $_.Note
    }
    [IO.File]::WriteAllText((Join-Path $OutDir $name), ($lines -join "`r`n") + "`r`n", $utf8Bom)
    Write-Host ('{0}: {1} 件' -f $name, ($lines.Count - 1))
}

New-Item -ItemType Directory -Force $OutDir | Out-Null
Write-Csv $sales '取引先' 'sales_sample.csv'
Write-Csv $expenses 'カテゴリ' 'expenses_sample.csv'

# CSV取込シートの練習用: 列の並びと見出しが違う別システムの CSV (Shift_JIS)
$other = @'
伝票番号,取引日,顧客名,摘要,税込金額,担当部署
D-1001,20261203,サンプル商事,業務システム保守（12月分）,"253,000",営業1課
D-1002,20261207,見本フーズ,ECサイト運用（12月分）,"198,000",営業2課
D-1003,20261210,モデル書店,在庫集計ツール改修（12月分）,"¥88,000",営業1課
D-1004,20261211,テスト製作所,生産管理ツール開発（12月分）,"462,000",営業1課
'@
[IO.File]::WriteAllText((Join-Path $OutDir 'import_other_format.csv'), ($other -replace "`r?`n", "`r`n") + "`r`n", $sjis)

# 入力チェックの確認用: わざと誤りを含む CSV
$bad = @'
日付,取引先,内容,金額,備考
2026/12/01,サンプル商事,正常な行,110000,
2026/02/30,サンプル商事,存在しない日付,50000,
,見本フーズ,日付なし,50000,
2099/01/01,見本フーズ,集計期間外の日付,50000,
2026/12/02,未登録の会社,マスタにない取引先,50000,
2026/12/03,ダミー不動産,金額が文字,五万円,
2026/12/04,ダミー不動産,金額なし,,
2026/12/05,モデル書店,マイナス金額,-3000,値引き
2026/12/06,モデル書店,金額が大きい,12000000,桁の誤りの例
2026/12/07,仮想トラベル,重複した行,40000,
2026/12/07,仮想トラベル,重複した行,40000,
'@
[IO.File]::WriteAllText((Join-Path $OutDir 'import_with_errors.csv'), ($bad -replace "`r?`n", "`r`n") + "`r`n", $utf8Bom)
