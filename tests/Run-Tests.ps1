<#
.SYNOPSIS
  dist/ のブックを実機の Excel で検証し、docs/テスト結果.md を書き出す。
.DESCRIPTION
  期待値は CSV から独立に計算する。dist/ のファイルは変更しない (複製して使う)。
  既定のプリンターには何も印刷しない (仮想プリンターでページ数だけを数える)。
#>
[CmdletBinding()]
param([string]$Dist, [string]$Report)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not $Dist) { $Dist = Join-Path $root 'dist' }
if (-not $Report) { $Report = Join-Path $root 'docs\テスト結果.md' }
. (Join-Path $root 'src\modules\00-Common.ps1')
. (Join-Path $root 'src\modules\01-Excel.ps1')
. (Join-Path $PSScriptRoot 'TestLib.ps1')
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

$sampleFile = '売上経費集計ツール_サンプル入り.xlsx'; $blankFile = '売上経費集計ツール.xlsx'
$S = @(Read-Sample 'sales_sample.csv'); $E = @(Read-Sample 'expenses_sample.csv')
$salesTotal = ($S | Measure-Object A -Sum).Sum; $expenseTotal = ($E | Measure-Object A -Sum).Sum
$day = ([datetime]'2026-04-01').ToOADate()
$work = Join-Path ([IO.Path]::GetTempPath()) ('xlsx-test-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $work | Out-Null
$xl = $null

try {
    # ======================================================================
    $group = 'A. ファイルの安全性と構成'
    foreach ($file in $sampleFile, $blankFile) {
        $zip = Read-Zip (Join-Path $Dist $file)
        Test "${file}: マクロ・外部リンク・外部接続を含まない" { $zip.Keys | Where-Object { $_ -match 'vbaProject|externalLink|connections|queryTable|embeddings' } }
        Test "${file}: 作成者名・ローカルパス・メールアドレスを含まない" {
            $ng = @([regex]::Escape($env:USERNAME), [regex]::Escape($env:COMPUTERNAME), [regex]::Escape((Split-Path $env:USERPROFILE -Leaf)), '[A-Za-z]:\\', 'absPath', '[\w.]+@[\w-]+\.\w+')
            foreach ($k in $zip.Keys) { foreach ($p in $ng) { if ($zip[$k] -match $p) { "$k に $p" } } }
            foreach ($t in 'dc:creator', 'cp:lastModifiedBy') { if ($zip['docProps/core.xml'] -match "<$t>[^<]+<") { $t } }
            if ($zip.Keys -match 'printerSettings') { 'プリンター設定が残っている' }
        }
        Test "${file}: Excel 2016 にない関数・動的配列を使っていない" {
            foreach ($k in @($zip.Keys) -match 'worksheets/|workbook\.xml$') {
                [regex]::Matches($zip[$k], '_xl(fn|ws|udf|pm)\.[\w.]+') | ForEach-Object Value | Sort-Object -Unique | Where-Object { $_ -notin '_xlfn.NUMBERVALUE', '_xlfn.AGGREGATE' } | ForEach-Object { "${k}: $_" }
                if ($zip[$k] -match '<f t="array"') { "$k に配列数式" }
            }
            if ($zip.Keys -match 'metadata\.xml') { '動的配列の情報がある' }
        }
    }
    Test 'スクリプトがすべて BOM 付き UTF-8' {
        Get-ChildItem $root -Recurse -Filter *.ps1 | Where-Object { $b = [IO.File]::ReadAllBytes($_.FullName); -not ($b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) } | ForEach-Object Name
    }

    Test 'スクリプトに構文エラーがなく、行数の上限が本体と自動取込で一致する' {
        Get-ChildItem $root -Recurse -Filter *.ps1 | ForEach-Object { $err = $null; [void][Management.Automation.Language.Parser]::ParseFile($_.FullName, [ref]$null, [ref]$err); if ($err) { "$($_.Name): $($err[0].Message)" } }
        $src = Get-Content (Join-Path $root 'tools\csv-import\Import-CsvFolder.ps1') -Encoding UTF8 -Raw
        if ($src -notmatch "FirstRow = $($Layout.InputFirst); \`$MaxRows = $($Layout.InputRows)") { '自動取込の行数設定が本体と違う' }
    }
    $xl = Start-Excel
    $wb = Open-Copy $sampleFile; Set-VirtualPrinter $xl
    Test '必須 8 シートがあり、計算シートだけが非表示' {
        $have = @($wb.Worksheets | ForEach-Object Name)
        'ダッシュボード', '売上入力', '経費入力', '月別集計', '年間集計', '取引先マスタ', '経費カテゴリマスタ', '操作マニュアル' | Where-Object { $_ -notin $have }
        $wb.Worksheets | Where-Object { ($_.Name -eq '計算') -eq ($_.Visible -eq -1) } | ForEach-Object { "$($_.Name) の表示状態" }
    }
    Test '入力セルは編集でき、それ以外は保護されている' {
        foreach ($k in $Sheets.Keys) { if ((Sheet $wb $k).ProtectContents -eq ($k -eq 'Csv')) { "$($Sheets[$k]) の保護状態" } }
        foreach ($p in @(@('Sales', 'B9:F5008', 'G9:K5008'), @('Expense', 'B9:F5008', 'G9:K5008'), @('Clients', 'C7:D106', 'E7:G106'), @('Cats', 'C7:D36', 'E7:G36'), @('Config', 'C6:C11', 'E6:E11'), @('Dashboard', 'C5:D5', 'B8:P11'))) {
            if ((Sheet $wb $p[0]).Range($p[1]).Locked -ne $false) { "$($p[0]) $($p[1]) がロックされている" }
            if ((Sheet $wb $p[0]).Range($p[2]).Locked -ne $true) { "$($p[0]) $($p[2]) がロックされていない" }
        }
        $blocked = $false; try { Put (Sheet $wb Sales) 'K9' 1 } catch { $blocked = $true }
        if (-not $blocked) { '数式セルに書き込めてしまう' }
    }
    Test 'プルダウンと入力規則が設定されている' {
        foreach ($p in @(@('Sales', 'B9', 4), @('Sales', 'C9', 3), @('Sales', 'E5008', 1), @('Expense', 'C5008', 3), @('Dashboard', 'C5', 3), @('Dashboard', 'G5', 3), @('Config', 'C8', 3), @('Clients', 'C7', 7), @('Csv', 'C5', 3))) {
            $v = (Sheet $wb $p[0]).Range($p[1]).Validation
            Same "$($p[0]) $($p[1]) の種類" $p[2] $v.Type
            if (-not $v.Value) { "$($p[0]) $($p[1]) の現在値が規則に違反" }
        }
    }

    # ======================================================================
    $group = "B. 集計の正確さ（サンプル $($S.Count + $E.Count) 件を独立計算と照合）"
    Test 'サンプルのブックに数式エラーがない' { Find-Errors $wb }
    Test '入力シートの件数・合計が CSV と一致し、全行が OK 判定' {
        $a = Sheet $wb Sales; $b = Sheet $wb Expense
        Same '売上件数' $S.Count $a.Range('B6').Value2; Same '売上合計' $salesTotal $a.Range('C6').Value2
        Same '経費件数' $E.Count $b.Range('B6').Value2; Same '経費合計' $expenseTotal $b.Range('C6').Value2
        foreach ($c in 'E6', 'F6') { Same "売上 $c" 0 $a.Range($c).Value2; Same "経費 $c" 0 $b.Range($c).Value2 }
    }
    Test 'カードの値・前月比・前年比（3 年度 × 通年と 12 か月 = 39 通り）' { Test-Cards $wb 1 (2024, 2025, 2026) (0..12) }
    foreach ($y in 2024, 2025, 2026) { Test "${y}年度の月別・取引先別・カテゴリ別集計" { Test-Reports $wb 1 $y } }
    Test '月別集計の前月比・前年同月比・利益率' {
        Put (Sheet $wb Dashboard) 'C5' 2026; $m = Sheet $wb Monthly
        foreach ($i in 1..12) {
            $x = Get-Expected 2026 $i 1; $r = 6 + $i
            Same "$i 月 売上前月比" $x.Mom[0] $m.Range("D$r").Value2; Same "$i 月 売上前年比" $x.Yoy[0] $m.Range("E$r").Value2
            Same "$i 月 経費前月比" $x.Mom[1] $m.Range("G$r").Value2; Same "$i 月 経費前年比" $x.Yoy[1] $m.Range("H$r").Value2
            Same "$i 月 利益率" $x.Values[3] $m.Range("K$r").Value2
        }
    }
    Test '年間集計（年度別、前年同期比、年度 × 月）' {
        $w = Sheet $wb Yearly
        foreach ($i in 0..2) {
            $fy = 2024 + $i; $x = Get-Expected $fy 0 1; $r = 6 + $i
            Same "$fy 売上" $x.Values[0] $w.Range("C$r").Value2; Same "$fy 経費" $x.Values[1] $w.Range("E$r").Value2; Same "$fy 利益" $x.Values[2] $w.Range("G$r").Value2
            Same "$fy 売上前年比" $x.Yoy[0] $w.Range("D$r").Value2; Same "$fy 経費前年比" $x.Yoy[1] $w.Range("F$r").Value2
            foreach ($q in 0..11) {
                $a = [datetime]::new($fy, 1, 1).AddMonths($q); $sv = SumOf $S $a $a.AddMonths(1)
                Same "$fy-$($q + 1) 売上" $sv $w.Cells.Item(19 + $i, 3 + $q).Value2
                Same "$fy-$($q + 1) 利益" ($sv - (SumOf $E $a $a.AddMonths(1))) $w.Cells.Item(32 + $i, 3 + $q).Value2
            }
        }
        Same '2026 のデータ欄' '11か月目まで' $w.Range('K8').Value2
    }
    Test 'グラフ 4 点の元データが選択条件に連動する' {
        $d = Sheet $wb Dashboard; Put $d 'C5' 2025; Put $d 'G5' '7月'; $a = [datetime]'2025-07-01'
        $values = { param($name, $n) @($d.ChartObjects($name).Chart.SeriesCollection($n).Values) }
        Same 'グラフ数' 4 $d.ChartObjects().Count
        Same '2025-01 売上' (SumOf $S ([datetime]'2025-01-01') ([datetime]'2025-02-01')) (& $values '売上推移グラフ' 2)[0]
        Same '前年 2024-12 売上' (SumOf $S ([datetime]'2024-12-01') ([datetime]'2025-01-01')) (& $values '売上推移グラフ' 1)[11]
        Same '2025-07 利益' ((SumOf $S $a $a.AddMonths(1)) - (SumOf $E $a $a.AddMonths(1))) (& $values '利益推移グラフ' 1)[6]
        Same '経費内訳の合計' (SumOf $E $a $a.AddMonths(1)) ((& $values '経費内訳グラフ' 1) | Measure-Object -Sum).Sum
        Same '取引先別の合計' (SumOf $S $a $a.AddMonths(1)) ((& $values '取引先別売上グラフ' 1) | Measure-Object -Sum).Sum
    }
    $wb.Close($false)

    # ======================================================================
    $group = 'C. 年度の切り替え'
    $wb = Open-Copy $sampleFile; $cfg = Sheet $wb Config
    Put $cfg 'C7' 2023; Put $cfg 'C8' 4
    Test '4 月始まりに変更: カード（4 年度 × 通年と 12 か月 = 52 通り）' { Test-Cards $wb 4 (2023, 2024, 2025, 2026) (0..12) }
    Test '4 月始まりに変更: 2025年度の月別・取引先別・カテゴリ別集計' { Test-Reports $wb 4 2025 }
    Test '4 月始まり: 見出しが 4月〜3月 の順になり、数式エラーがない' {
        Same '先頭' '4月' (Sheet $wb ByClient).Range('D5').Value2; Same '末尾' '3月' (Sheet $wb ByClient).Range('O5').Value2
        Find-Errors $wb
    }
    Put $cfg 'C8' 12
    Test '12 月始まり（端の値）: カード' { Test-Cards $wb 12 (2023, 2024, 2025) (0, 1, 2, 12) }
    Put $cfg 'C8' 1; Put $cfg 'C7' 2025
    Test '集計開始年度を 2025 にすると、2024 年分はエラーとして件数が表示される' {
        $n = @($S | Where-Object { $_.D.Year -eq 2024 }).Count
        Same '対象外の件数' $n (Sheet $wb Sales).Range('E6').Value2
        if ((Sheet $wb Dashboard).Range('B6').Text -notmatch "売上エラー${n}件") { 'ダッシュボードに件数が出ていない' }
        Same '集計額' (SumOf $S ([datetime]'2025-01-01') ([datetime]'2027-01-01')) (Sheet $wb Sales).Range('C6').Value2
    }
    $wb.Close($false)

    $wb = Open-Copy $blankFile; $cfg = Sheet $wb Config; $sa = Sheet $wb Sales
    Put $cfg 'C7' 2024; Put $cfg 'C8' 4
    $name = (Sheet $wb Clients).Range('C7').Value2
    Write-Rows $sa @(
        @('2024/3/31', $name, '開始日の前日', 1), @('2024/4/1', $name, '開始日', 10), @('2025/3/31', $name, '年度末', 100), @('2025/4/1', $name, '翌年度初日', 1000),
        @('2028/2/29', $name, 'うるう日', 10000), @('2034/3/31', $name, '10 年度目の最終日', 100000), @('2034/4/1', $name, '範囲の翌日', 1000000))
    Test '年度の境界日・うるう日・10 年度目の最終日が正しい年度に入る' {
        $w = Sheet $wb Yearly
        Same '2024' 110 $w.Range('C6').Value2; Same '2025' 1000 $w.Range('C7').Value2; Same '2027' 10000 $w.Range('C9').Value2; Same '2033' 100000 $w.Range('C15').Value2
        foreach ($r in 9, 15) { Same "行 $r" 'エラー：日付が集計期間外' $sa.Range("G$r").Value2 }
    }
    $wb.Close($false)

    # ======================================================================
    $group = 'D. 入力ミスの検知と入力値のゆらぎ'
    $wb = Open-Copy $blankFile; $sa = Sheet $wb Sales
    $cases = @(
        @('正常', @($day, $name, 'a1', 1000), 'OK', 1000),
        @('日付が空欄', @($null, $name, 'a2', 1000), 'エラー：日付を確認', '対象外'),
        @('存在しない日付', @("'2026/2/30", $name, 'a3', 1000), 'エラー：日付を確認', '対象外'),
        @('日付が文字', @('来月', $name, 'a4', 1000), 'エラー：日付を確認', '対象外'),
        @('期間外の日付', @(([datetime]'2099-01-01').ToOADate(), $name, 'a5', 1000), 'エラー：日付が集計期間外', '対象外'),
        @('金額が空欄', @($day, $name, 'a6', $null), 'エラー：金額を確認', '対象外'),
        @('金額が文字', @($day, $name, 'a7', '五万円'), 'エラー：金額を確認', '対象外'),
        @('取引先が空欄', @($day, $null, 'a8', 1000), '要確認：取引先が未入力', 1000),
        @('取引先が未登録', @($day, '未登録社', 'a9', 1000), '要確認：取引先が未登録', 1000),
        @('金額が 0', @($day, $name, 'a10', 0), '要確認：金額が0円', 0),
        @('マイナス金額', @($day, $name, 'a11', -500), '要確認：マイナス金額', -500),
        @('小数', @($day, $name, 'a12', 10.5), '要確認：金額に小数', 10.5),
        @('要確認金額ちょうど', @($day, $name, 'a13', 1000000), '要確認：金額が大きい', 1000000),
        @('要確認金額より 1 円少ない', @($day, $name, 'a14', 999999), 'OK', 999999),
        @('重複 1 行目', @($day, $name, 'a15', 700), '要確認：重複の可能性', 700),
        @('重複 2 行目', @($day, $name, 'a15', 700), '要確認：重複の可能性', 700),
        @('文字列の日付', @("'2026/4/1", $name, 'a17', 1000), 'OK', 1000),
        @('8 桁の日付（数値）', @(20260401, $name, 'a18', 1000), 'OK', 1000),
        @('8 桁の日付（文字列）', @("'20260401", $name, 'a19', 1000), 'OK', 1000),
        @('全角の日付', @("'２０２６/４/１", $name, 'a20', 1000), 'OK', 1000),
        @('¥ とカンマ付きの金額', @($day, $name, 'a21', "'¥12,000"), 'OK', 12000),
        @('全角の金額', @($day, $name, 'a22', "'１２０００円"), 'OK', 12000),
        @('△ のマイナス', @($day, $name, 'a23', "'△500"), '要確認：マイナス金額', -500),
        @('取引先の前後に空白', @($day, "  $name ", 'a24', 1000), 'OK', 1000),
        @('空文字列だけの貼り付け', @("'", "'", "'", "'"), '', ''),
        @('内容が空欄', @($day, $name, $null, 1000), 'OK', 1000)
    )
    Write-Rows $sa @($cases | ForEach-Object { , $_[1] })
    $row = 9
    foreach ($c in $cases) {
        Test "$($c[0]) → $(if ($c[2]) { $c[2] } else { '空行として扱う' })" { Same '判定' $c[2] "$($sa.Range("G$row").Value2)"; Same '集計金額' $c[3] $sa.Range("K$row").Value2 }
        $row++
    }
    Test '誤りを含んでも数式エラーがなく、合計は有効な行だけの和になる' {
        $sum = ($cases | Where-Object { $_[3] -isnot [string] } | ForEach-Object { $_[3] } | Measure-Object -Sum).Sum
        Same '合計' $sum $sa.Range('C6').Value2; Same '取引先別の合計' $sum (Sheet $wb ByClient).Range('P6').Value2
        Same '点検（差額）' 0 (Sheet $wb Calc).Range('B37').Value2; Same '点検（内訳）' 0 (Sheet $wb Calc).Range('B39').Value2
        Find-Errors $wb
    }
    Test '#N/A などのエラー値が貼り付けられても集計が止まらない' {
        $before = $sa.Range('C6').Value2
        $sa.Range('B60').Formula = '=NA()'; $sa.Range('E61').Formula = '=1/0'; Put $sa 'B61' $day
        Same '行 60' 'エラー：日付を確認' $sa.Range('G60').Value2; Same '行 61' 'エラー：金額を確認' $sa.Range('G61').Value2
        Same '合計' $before $sa.Range('C6').Value2
    }
    Test '入力セルを切り取って別の行へ貼り付けても補助列が壊れない' {
        [void]$sa.Range('B9:F9').Cut($sa.Range('B70'))
        Same '元の行' '' "$($sa.Range('G9').Value2)"; Same '移動先' 1000 $sa.Range('K70').Value2
    }
    Test 'マスタの重複と前後の空白を検知する' {
        $m = Sheet $wb Clients; Put $m 'C8' '重複社'; Put $m 'C9' '重複社'; Put $m 'C10' ' 空白社'
        Same 'C8' 'エラー：名前が重複' $m.Range('G8').Value2; Same 'C10' 'エラー：前後に空白' $m.Range('G10').Value2
    }
    Test '未登録の取引先をマスタに登録すると判定が OK に変わる' { Put (Sheet $wb Clients) 'C11' '未登録社'; Same '判定' 'OK' $sa.Range('G17').Value2 }
    $wb.Close($false)

    # ======================================================================
    $group = 'E. 空データ・異常値・上限'
    $wb = Open-Copy $blankFile; $d = Sheet $wb Dashboard
    Test 'データが 0 件でも数式エラーがなく、比率は「—」になる' {
        Find-Errors $wb
        Same '売上' 0 $d.Range('B9').Value2; Same '利益率' '—' $d.Range('N9').Value2; Same '前月比' '—' $d.Range('D10').Value2
    }
    Test '経費だけの月（売上 0）は、利益がマイナス、利益率は「—」' {
        Write-Rows (Sheet $wb Expense) @(, @($day, (Sheet $wb Cats).Range('C7').Value2, 'x', 3000))
        Same '利益' -3000 $d.Range('J9').Value2; Same '利益率' '—' $d.Range('N9').Value2; Find-Errors $wb
    }
    Test '設定と選択条件をすべて消しても既定値で動き、設定のエラーを表示する' {
        foreach ($s in $wb.Worksheets) { $s.Unprotect() }
        [void](Sheet $wb Config).Range('C6:C11').ClearContents(); [void]$d.Range('C5:D5').ClearContents(); [void]$d.Range('G5:H5').ClearContents()
        Find-Errors $wb
        if ((Sheet $wb Config).Range('E7').Value2 -notlike 'エラー*') { '設定シートにエラーが出ていない' }
        if ($d.Range('B6').Text -notmatch '設定・マスタのエラー') { 'ダッシュボードにエラーが出ていない' }
    }
    $wb.Close($false)

    $wb = Open-Copy $blankFile; $sa = Sheet $wb Sales; $d = Sheet $wb Dashboard
    $xl.Calculation = -4135
    $names = New-Object 'object[,]' 100, 1; for ($i = 0; $i -lt 100; $i++) { $names[$i, 0] = '架空{0:d3}社' -f ($i + 1) }
    Put (Sheet $wb Clients) 'C7:C106' $names
    $cat = (Sheet $wb Cats).Range('C7').Value2
    foreach ($k in 'Sales', 'Expense') {
        $data = New-Object 'object[,]' 5000, 4
        for ($i = 0; $i -lt 5000; $i++) {
            $data[$i, 0] = $day - 90 + ($i % 3600); $data[$i, 1] = $(if ($k -eq 'Sales') { $names[($i % 100), 0] } else { $cat })
            $data[$i, 2] = "大量データ $i"; $data[$i, 3] = [double](1000 + $i)
        }
        Put (Sheet $wb $k) 'B9:E5008' $data
    }
    $xl.Calculation = -4105
    Test '上限（売上・経費 各 5,000 行、取引先 100 件）で合計が一致する' {
        $sum = 5000 * 1000 + 4999 * 5000 / 2
        Same '売上合計' $sum $sa.Range('C6').Value2; Same '年度別の合計' $sum $xl.WorksheetFunction.Sum((Sheet $wb Yearly).Range('C6:C15'))
        Same '点検' 0 (Sheet $wb Calc).Range('B41').Value2
        if ($sa.Range('D6').Text -notmatch '上限') { '上限の案内が出ていない' }
        Find-Errors $wb
    }
    Test '上限データで、1 件の修正と年度切替が 5 秒以内に反映される' {
        $sw = [Diagnostics.Stopwatch]::StartNew(); Put $sa 'E9' 2000; $t1 = $sw.Elapsed.TotalSeconds
        $sw.Restart(); Put $d 'C5' 2028; $t2 = $sw.Elapsed.TotalSeconds
        $sw.Restart(); $xl.CalculateFull(); $t3 = $sw.Elapsed.TotalSeconds
        $metrics['上限データで 1 件修正'] = '{0:N2} 秒' -f $t1; $metrics['上限データで年度切替'] = '{0:N2} 秒' -f $t2; $metrics['上限データで全再計算'] = '{0:N2} 秒' -f $t3
        if ($t1 -gt 5 -or $t2 -gt 5) { '{0:N1} 秒 / {1:N1} 秒' -f $t1, $t2 }
    }
    $wb.Close($false)

    # ======================================================================
    $group = 'F. CSV取込シート'
    $wb = Open-Copy $sampleFile; $cs = Sheet $wb Csv; $sa = Sheet $wb Sales
    Paste-Csv $wb 'import_other_format.csv'
    Test '別形式の CSV（Shift_JIS・見出し違い・8 桁日付・¥ 付き）を自動判定して変換する' {
        Same '日付の列' '取引日' $cs.Range('C7').Value2; Same '取引先の列' '顧客名' $cs.Range('C8').Value2; Same '内容の列' '摘要' $cs.Range('C9').Value2; Same '金額の列' '税込金額' $cs.Range('C10').Value2
        Same '件数' 4 $cs.Range('N7').Value2; Same 'エラー' 0 $cs.Range('N8').Value2; Same '合計' 1001000 $cs.Range('N10').Value2
        Same '日付' ([datetime]'2026-12-03').ToOADate() $cs.Range('M17').Value2; Same '状況' '取り込めます。' $cs.Range('M11').Value2
    }
    Test '変換結果を売上入力へ値貼り付けすると、合計とカードに反映される' {
        $before = $sa.Range('C6').Value2
        $cs.Activate(); [void]$cs.Range('M17:Q20').Copy(); $sa.Activate(); [void]$sa.Range("B$(9 + $S.Count)").PasteSpecial(-4163); Set-Prop $xl 'CutCopyMode' $false
        Same '売上合計' ($before + 1001000) $sa.Range('C6').Value2; Same 'エラー' 0 $sa.Range('E6').Value2; Same '要確認' 0 $sa.Range('F6').Value2
        $d = Sheet $wb Dashboard; Put $d 'C5' 2026; Put $d 'G5' '12月'; Same '12 月の売上カード' 1001000 $d.Range('B9').Value2
    }
    Test '登録済みの CSV をもう一度貼り付けると重複として表示する' { Same '要確認' 4 $cs.Range('N9').Value2; Same '判定' '要確認：重複・登録済みの可能性' $cs.Range('R17').Value2 }
    [void]$cs.Range('B16:K1016').ClearContents(); Paste-Csv $wb 'import_with_errors.csv'
    Test '誤りを含む CSV の判定（11 行）' {
        $want = 'OK', 'エラー：日付を確認', 'エラー：日付を確認', 'エラー：日付が集計期間外', '要確認：名前が未登録', 'エラー：金額を確認', 'エラー：金額を確認', '要確認：マイナス金額', '要確認：金額が大きい', '要確認：重複・登録済みの可能性', '要確認：重複・登録済みの可能性'
        foreach ($i in 0..10) { Same "$($i + 1) 行目" $want[$i] "$($cs.Range("R$(17 + $i)").Value2)" }
    }
    Test '列の手動指定が自動判定より優先される' {
        Put $cs 'D9' '備考'; Same '列' '備考' $cs.Range('C9').Value2; Same '値' '値引き' $cs.Range('O24').Value2
        [void]$cs.Range('D9').ClearContents()
    }
    Test '未貼り付けのときと、1 列に貼り付けたときに案内を出す' {
        [void]$cs.Range('B16:K1016').ClearContents(); if ($cs.Range('M11').Text -notmatch 'まだ貼り付けられていません') { '未貼り付けの案内がない' }
        Put $cs 'B16' '日付,取引先,内容,金額'; if ($cs.Range('M11').Text -notmatch '区切り位置') { '1 列貼り付けの案内がない' }
    }
    Test '経費の CSV も変換でき、登録済みの行をすべて検知する' {
        [void]$cs.Range('B16:K1016').ClearContents(); Put $cs 'C5' '経費'; Paste-Csv $wb 'expenses_sample.csv'
        Same '件数' $E.Count $cs.Range('N7').Value2; Same '合計' $expenseTotal $cs.Range('N10').Value2; Same '登録済み' $E.Count $cs.Range('N9').Value2
    }
    Test 'CSV取込シートに数式エラーがない' { Find-Errors $wb }
    $wb.Close($false)

    # ======================================================================
    $group = 'G. CSV 自動取込スクリプト（任意機能）'
    $dir = Join-Path $work 'import'; $in = Join-Path $dir '取込'; New-Item -ItemType Directory $in | Out-Null
    $tool = Join-Path $root 'tools\csv-import\Import-CsvFolder.ps1'
    $target = Join-Path $dir $sampleFile; Copy-Item (Join-Path $Dist $sampleFile) $target
    $injection = @('日付,カテゴリ,内容,金額,備考', '2026/12/01,雑費,"=HYPERLINK(""http://example.invalid"",""x"")",500,=1+1', '2026/12/02,雑費,1-2,600,') -join "`r`n"
    $place = {
        Copy-Item (Join-Path $root 'samples\import_other_format.csv') (Join-Path $in '売上_別形式.csv')
        Copy-Item (Join-Path $root 'samples\import_with_errors.csv') (Join-Path $in '売上_誤り.csv')
        [IO.File]::WriteAllText((Join-Path $in '経費_数式.csv'), $injection, (New-Object Text.UTF8Encoding $true))
    }
    & $place; $hash = (Get-FileHash $target).Hash
    & $tool -Workbook $target -Folder $in -DryRun -WarningAction SilentlyContinue 6>$null
    Test '確認モード（-DryRun）ではブックと CSV を変更しない' { if ((Get-FileHash $target).Hash -ne $hash) { 'ブックが変わった' }; Same 'CSV の数' 3 @(Get-ChildItem $in -Filter *.csv).Count }
    & $tool -Workbook $target -Folder $in -WarningAction SilentlyContinue 6>$null
    $wb = $xl.Workbooks.Open($target, 0)
    Test '売上 2 ファイルと経費 1 ファイルを追加し、読み取れない行だけ除外する' {
        # 誤り CSV 11 行のうち、日付不正 2 行と金額不正 2 行を除外。期間外 1 行は追加され、シート側でエラー表示になる
        Same '売上件数' ($S.Count + 4 + 7) (Sheet $wb Sales).Range('B6').Value2; Same '経費件数' ($E.Count + 2) (Sheet $wb Expense).Range('B6').Value2
        Same '期間外のエラー表示' 1 (Sheet $wb Sales).Range('E6').Value2
    }
    Test '「=」で始まる文字を数式として実行しない（CSV インジェクション対策）' {
        $ex = Sheet $wb Expense; $r = 9 + $E.Count
        foreach ($a in "D$r", "F$r") { if ($ex.Range($a).HasFormula) { "$a が数式になっている" } }
        Same '備考' '=1+1' $ex.Range("F$r").Value2; Same '内容' '1-2' $ex.Range("D$($r + 1)").Value2; Same '合計' ($expenseTotal + 1100) $ex.Range('C6').Value2
    }
    $wb.Close($false)
    Test '変更前のバックアップが作られ、処理した CSV は「取込済み」へ移る' {
        $bk = @(Get-ChildItem $dir -Filter '*_backup_*.xlsx'); Same 'バックアップ数' 1 $bk.Count
        if ((Get-FileHash $bk[0].FullName).Hash -ne $hash) { 'バックアップの内容が元と違う' }
        Same '残り' 0 @(Get-ChildItem $in -Filter *.csv).Count; Same '移動先' 3 @(Get-ChildItem (Join-Path $in '取込済み')).Count
    }
    & $place; $hash = (Get-FileHash $target).Hash
    & $tool -Workbook $target -Folder $in -WarningAction SilentlyContinue 6>$null
    Test '同じ CSV を再実行しても二重登録されない' { if ((Get-FileHash $target).Hash -ne $hash) { 'ブックが変わった' } }
    Test 'ブックを開いたままだと中止し、理由を表示する' {
        $wb2 = $xl.Workbooks.Open($target, 0); $msg = ''
        try { & $tool -Workbook $target -Folder $in 6>$null } catch { $msg = $_.Exception.Message } finally { $wb2.Close($false) }
        if ($msg -notmatch 'Excel を閉じて') { "メッセージ: $msg" }
    }

    # ======================================================================
    $group = 'H. 印刷'
    $wb = Open-Copy $sampleFile; Set-VirtualPrinter $xl
    foreach ($p in @(@('Dashboard', 1), @('Monthly', 1), @('Yearly', 1), @('ByClient', 1), @('ByCat', 1), @('Clients', 1), @('Cats', 1), @('Config', 1), @('Csv', 1), @('Manual', 2), @('Sales', 4), @('Expense', 8))) {
        Test "$($Sheets[$p[0]]): A4・横幅 1 ページ・$($p[1]) ページ以内" {
            $s = (Sheet $wb $p[0]).PageSetup; Same '用紙' 9 $s.PaperSize; Same '横' 1 $s.FitToPagesWide
            if ($s.Pages.Count -gt $p[1]) { "$($s.Pages.Count) ページ" }
        }
    }
    $wb.Close($false)
    $metrics['Excel'] = "$($xl.Version)（ビルド $($xl.Build)）"
}
finally {
    $wb = $sa = $cs = $d = $cfg = $null
    if ($xl) { Stop-Excel $xl }
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Report $Report
if ($results | Where-Object { -not $_.Ok }) { exit 1 }
