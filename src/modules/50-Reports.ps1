# 月別集計・年間集計・取引先別集計・カテゴリ別集計 (すべて計算シートを参照)

$Calc = "'$($Sheets.Calc)'!"

function Add-ChangeColor($r, [string]$first, [bool]$upIsGood) {
    # 増減の色。売上・利益は増加が青、経費は増加が赤
    $up, $down = $(if ($upIsGood) { 'Blue', 'ErrText' } else { 'ErrText', 'Blue' })
    Add-Rule $r "=AND(ISNUMBER($first),$first>0)" @{ Fg = $up }
    Add-Rule $r "=AND(ISNUMBER($first),$first<0)" @{ Fg = $down }
}

function Build-Monthly($wb) {
    $ws = $wb.Worksheets.Item($Sheets.Monthly)
    Initialize-Sheet $ws @(2, 16, 15, 12, 13, 15, 12, 13, 15, 15, 11, 10, 2)
    Add-Title $ws '月別集計' '年度はダッシュボードで切り替えます。' 'L'
    Set-Cell $ws 'B4' '=選択_年度&"年度 月別集計"' @{ Bold = $true; Size = 12; Fg = 'Navy'; Height = 24 }
    foreach ($g in @(@('C5:E5', '売上'), @('F5:H5', '経費'), @('I5:K5', '利益'))) {
        Set-Cell $ws $g[0] $null @{ Bg = 'Pale'; Fg = 'Navy'; Bold = $true; Align = 'C' }
        Set-Cell $ws ($g[0] -replace ':.*') $g[1]
        $ws.Range($g[0]).HorizontalAlignment = 7    # 選択範囲内で中央 (セル結合しない)
    }
    Add-Header $ws 'B6:L6' @('年月', '金額', '前月比', '前年同月比', '金額', '前月比', '前年同月比', '金額', '前年同月差', '利益率', '件数')
    $i = "選択_年度先頭+ROW()-7"; $rg = { param($c) "INDEX(${Calc}`$${c}`$3:`$${c}`$122,$i)" }
    $cols = [ordered]@{ B = 'X'; C = 'AA'; D = 'AF'; E = 'AG'; F = 'AB'; G = 'AH'; H = 'AI'; I = 'AC'; J = 'AJ'; K = 'AE'; L = 'AD' }
    foreach ($k in $cols.Keys) { $ws.Range("${k}7:${k}18").Formula = "=$(& $rg $cols[$k])" }
    $yr = { param($c) "INDEX(${Calc}`$${c}`$3:`$${c}`$12,選択_年度-設定_開始年度+1)" }
    Set-Cell $ws 'B19' '年度合計'
    foreach ($p in @(@('C', 'G'), @('E', 'O'), @('F', 'H'), @('H', 'P'), @('I', 'I'), @('J', 'Q'), @('K', 'J'), @('L', 'F'))) { $ws.Range("$($p[0])19").Formula = "=$(& $yr $p[1])" }
    Set-Style $ws.Range('B7:L19') @{ Height = 23; Bottom = 'Line'; Align = 'R' }
    Set-Style $ws.Range('B7:B19') @{ Fmt = $Fmt.Month; Align = 'C' }
    foreach ($a in 'C7:C19', 'F7:F19', 'I7:I19') { $ws.Range($a).NumberFormat = $Fmt.YenDash }
    foreach ($a in 'D7:E19', 'G7:H19') { $ws.Range($a).NumberFormat = $Fmt.Change }
    $ws.Range('J7:J19').NumberFormat = $Fmt.Diff; $ws.Range('K7:K19').NumberFormat = $Fmt.Pct; $ws.Range('L7:L19').NumberFormat = '#,##0;-#,##0;"-"'
    Set-Style $ws.Range('B19:L19') @{ Bg = 'Calc'; Bold = $true }
    Add-ChangeColor $ws.Range('D7:E19') 'D7' $true
    Add-ChangeColor $ws.Range('G7:H19') 'G7' $false
    Add-ChangeColor $ws.Range('J7:J19') 'J7' $true
    Add-Rule $ws.Range('B7:L18') '=AND(選択_月位置>0,ROW()-6=選択_月位置)' @{ Bg = 'Input' }
    Set-Cell $ws 'B21' '・増減率は「当月 ÷ 比較月 − 1」です。比較する月にデータがない、または 0 以下のときは「—」と表示します。' @{ Fg = 'Sub'; Size = 9 }
    Set-Cell $ws 'B22' '・年度合計の前年比は、データがある最終月までの同じ月数どうしを比べています。' @{ Fg = 'Sub'; Size = 9 }
    Set-Print $ws "='$($Sheets.Monthly)'!`$B`$2:`$L`$22" $true 1
    Protect-Sheet $ws
}

function Build-Yearly($wb) {
    $ws = $wb.Worksheets.Item($Sheets.Yearly)
    Initialize-Sheet $ws (@(2, 16) + @(12.5) * 13 + @(2))
    Add-Title $ws '年間集計' '集計開始年度は「設定」シートで変更できます。' 'O'
    Set-Cell $ws 'B4' '年度別の損益' @{ Bold = $true; Size = 12; Fg = 'Navy'; Height = 24 }
    Add-Header $ws 'B5:L5' @('年度', '売上', '前年同期比', '経費', '前年同期比', '利益', '前年同期差', '利益率', '件数', 'データ', '期間')
    $src = [ordered]@{ B = 'D'; C = 'G'; D = 'O'; E = 'H'; F = 'P'; G = 'I'; H = 'Q'; I = 'J'; J = 'F' }
    foreach ($k in $src.Keys) { $ws.Range("${k}6:${k}15").Formula = "=${Calc}$($src[$k])3" }
    $ws.Range('K6:K15').Formula = "=IF(${Calc}E3=0,`"なし`",IF(${Calc}E3=12,`"12か月`",${Calc}E3&`"か月目まで`"))"
    $ws.Range('L6:L15').Formula = '=TEXT(DATE(B6,設定_開始月,1),"yy/m")&"〜"&TEXT(DATE(B6,設定_開始月+11,1),"yy/m")'
    Set-Style $ws.Range('B6:L15') @{ Height = 22; Bottom = 'Line'; Align = 'R' }
    Set-Style $ws.Range('B6:B15') @{ Fmt = $Fmt.FY; Align = 'C'; Bold = $true }
    foreach ($a in 'C6:C15', 'E6:E15', 'G6:G15') { $ws.Range($a).NumberFormat = $Fmt.YenDash }
    foreach ($a in 'D6:D15', 'F6:F15') { $ws.Range($a).NumberFormat = $Fmt.Change }
    $ws.Range('H6:H15').NumberFormat = $Fmt.Diff; $ws.Range('I6:I15').NumberFormat = $Fmt.Pct; $ws.Range('J6:J15').NumberFormat = '#,##0;-#,##0;"-"'
    Set-Style $ws.Range('K6:L15') @{ Align = 'C'; Fg = 'Sub'; Size = 9 }
    Add-ChangeColor $ws.Range('D6:D15') 'D6' $true
    Add-ChangeColor $ws.Range('F6:F15') 'F6' $false
    Add-ChangeColor $ws.Range('H6:H15') 'H6' $true
    Add-Rule $ws.Range('B6:L15') '=$B6=選択_年度' @{ Bg = 'Input' }

    # 年度 × 月
    foreach ($t in @(@(17, '年度 × 月の売上', 'AA'), @(30, '年度 × 月の利益', 'AC'))) {
        $h = $t[0] + 1; $s = $h + 1; $e = $s + 9
        Set-Cell $ws "B$($t[0])" $t[1] @{ Bold = $true; Size = 12; Fg = 'Navy'; Height = 26 }
        Add-Header $ws "B${h}:O$h" @('年度')
        $ws.Range("C${h}:N$h").Formula = "=INDEX(一覧_月,COLUMN()-1)"
        Set-Value $ws.Range("O$h") '合計'
        $ws.Range("B${s}:B$e").Formula = "=${Calc}D3"
        $ws.Range("C${s}:N$e").Formula = "=INDEX(${Calc}`$$($t[2])`$3:`$$($t[2])`$122,(ROW()-$s)*12+COLUMN()-2)"
        $ws.Range("O${s}:O$e").Formula = "=SUM(C${s}:N$s)"
        Set-Style $ws.Range("B${s}:O$e") @{ Height = 20; Bottom = 'Line'; Align = 'R'; Fmt = $Fmt.YenDash }
        Set-Style $ws.Range("B${s}:B$e") @{ Fmt = $Fmt.FY; Align = 'C'; Bold = $true }
        Set-Style $ws.Range("O${s}:O$e") @{ Bg = 'Calc'; Bold = $true }
    }
    Set-Cell $ws 'B43' '・期中の年度は「データがある最終月まで」を前年度の同じ月数と比べています（前年同期比）。' @{ Fg = 'Sub'; Size = 9 }
    Set-Print $ws "='$($Sheets.Yearly)'!`$B`$2:`$O`$43" $true 1
    Protect-Sheet $ws
}

function Build-Breakdown($wb, [string]$sheet, [string]$kind, [string]$noun, [int]$rows, [string[]]$c, [bool]$upIsGood) {
    # $c: 計算シートの 番号 / 名前 / 年度計 / 前年同期計 / 順位(年度) の列
    $ws = $wb.Worksheets.Item($sheet)
    $f = 7; $l = $f + $rows; $cl = 3 + $rows
    Initialize-Sheet $ws (@(2, 6, 24) + @(11.5) * 12 + @(13, 9, 13, 11, 2))
    Add-Title $ws $sheet '' 'S'
    Set-Cell $ws 'D3' "年度はダッシュボードで切り替えます。金額の大きい順に並びます。" @{ Fg = 'Sub' }
    Set-Cell $ws 'B4' "=選択_年度&`"年度 $($noun)別$($kind)`"" @{ Bold = $true; Size = 12; Fg = 'Navy'; Height = 24 }
    Add-Header $ws 'B5:S5' @('順位', $noun)
    $ws.Range('D5:O5').Formula = '=INDEX(一覧_月,COLUMN()-2)'
    $i = 0; foreach ($h in '年度合計', '構成比', '前年同期', '前年同期比') { Set-Value $ws.Range("$('PQRS'[$i++])5") $h }
    $ix = { param($col) "INDEX(${Calc}`$${col}`$3:`$${col}`$$cl,${Calc}`$$($c[4])3)" }
    $has = "${Calc}`$$($c[4])3=`"`""
    $ws.Range("B${f}:B$l").Formula = "=IF($has,`"`",ROW()-6)"
    $ws.Range("C${f}:C$l").Formula = "=IF($has,`"`",$(& $ix $c[1]))"
    $ws.Range("D${f}:O$l").Formula = "=IF($has,`"`",SUMIFS($($kind)_金額,$($kind)_番号,$(& $ix $c[0]),$($kind)_年月,INDEX(${Calc}`$X`$3:`$X`$122,選択_年度先頭+COLUMN()-4)))"
    $ws.Range("P${f}:P$l").Formula = "=IF($has,`"`",SUM(D${f}:O$f))"
    $ws.Range("Q${f}:Q$l").Formula = "=IF(`$B$f=`"`",`"`",IF(`$P`$6>0,P$f/`$P`$6,`"—`"))"
    $ws.Range("R${f}:R$l").Formula = "=IF($has,`"`",$(& $ix $c[3]))"
    $ws.Range("S${f}:S$l").Formula = "=IF(`$B$f=`"`",`"`",IF(R$f<=0,`"—`",P$f/R$f-1))"
    Set-Cell $ws 'C6' '合計'
    $ws.Range('D6:P6').Formula = "=SUM(D${f}:D$l)"
    $ws.Range('Q6').Formula = '=IF($P$6>0,1,"—")'; $ws.Range('R6').Formula = "=SUM(R${f}:R$l)"; $ws.Range('S6').Formula = '=IF(R6<=0,"—",P6/R6-1)'
    Set-Style $ws.Range("B6:S$l") @{ Height = 20; Align = 'R'; Fmt = $Fmt.YenDash }
    Set-Style $ws.Range("B6:B$l") @{ Align = 'C'; Fg = 'Sub'; Fmt = '0' }
    Set-Style $ws.Range("C6:C$l") @{ Align = 'L'; Indent = 1 }
    Set-Style $ws.Range("Q6:Q$l") @{ Fmt = $Fmt.Pct }
    Set-Style $ws.Range("S6:S$l") @{ Fmt = $Fmt.Change }
    Set-Style $ws.Range('B6:S6') @{ Bg = 'Calc'; Bold = $true; Bottom = 'Line' }
    Add-Rule $ws.Range("B${f}:S$l") "=`$B$f<>`"`"" @{ Bottom = 'Line' }
    Add-ChangeColor $ws.Range("S6:S$l") 'S6' $upIsGood
    Set-Freeze $ws 'D7'
    Set-Print $ws ("='{0}'!`$B`$2:INDEX('{0}'!`$S:`$S,MAX(12,6+COUNT({1}`${2}`$3:`${2}`${3})))" -f $sheet, $Calc, $c[4], $cl) $true 0 '$5:$6'
    Protect-Sheet $ws
}

function Build-Reports($wb, $options) {
    Build-Monthly $wb
    Build-Yearly $wb
    Build-Breakdown $wb $Sheets.ByClient '売上' '取引先' $Layout.ClientRows @('AM', 'AN', 'AO', 'AP', 'AU') $true
    Build-Breakdown $wb $Sheets.ByCat '経費' 'カテゴリ' $Layout.CatRows @('AX', 'AY', 'AZ', 'BA', 'BF') $false
}
