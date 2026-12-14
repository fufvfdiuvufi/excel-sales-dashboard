# ダッシュボード
#   列: B-D / F-H / J-L / N-P がカード 4 枚分、E・I・M は余白

function Build-Dashboard($wb, $options) {
    $ws = $wb.Worksheets.Item($Sheets.Dashboard)
    $w = 12.5; $g = 1.8
    Initialize-Sheet $ws @(2, $w, $w, $w, $g, $w, $w, $w, $g, $w, $w, $w, $g, $w, $w, $w, 2)
    $ws.Rows.Item(1).RowHeight = 8

    # タイトルと移動リンク
    Set-Cell $ws 'B2:P2' $null @{ Bg = 'Navy'; Fg = 'White'; Height = 38 }
    Set-Cell $ws 'B2' '売上・経費ダッシュボード' @{ Size = 18; Bold = $true; Indent = 1 }
    Set-Cell $ws 'J2:P2' $null @{ Merge = $true; Align = 'R'; Size = 11 }
    $ws.Range('J2').Formula = "=IF(LEN('$($Sheets.Config)'!C6)=0,`"`",'$($Sheets.Config)'!C6&`"　`")&`"（`"&'$($Sheets.Config)'!C9&`"・円）　`""
    $i = 0
    foreach ($k in 'Sales', 'Expense', 'Csv', 'Monthly', 'Yearly', 'ByClient', 'ByCat', 'Clients', 'Cats', 'Config', 'Manual') {
        $a = "$('BCDFGHJKLNO'[$i++])3"
        Add-Link $ws $a $Sheets[$k] 'A1' $Sheets[$k]
        Set-Style $ws.Range($a) @{ Align = 'C'; Size = 8 }
        $ws.Range($a).ShrinkToFit = $true
    }
    $ws.Rows.Item(3).RowHeight = 22; $ws.Rows.Item(4).RowHeight = 6

    # 絞り込み
    $ws.Rows.Item(5).RowHeight = 28
    Set-Cell $ws 'B5' '年度を選択' @{ Bold = $true; Align = 'R' }
    Set-Cell $ws 'C5:D5' $null @{ Merge = $true; Bg = 'Input'; Align = 'C'; Bold = $true; Size = 13; Unlock = $true; Fmt = $Fmt.FY }
    Set-Value $ws.Range('C5') $options.FY
    Set-Cell $ws 'F5' '月を選択' @{ Bold = $true; Align = 'R' }
    Set-Cell $ws 'G5:H5' $null @{ Merge = $true; Bg = 'Input'; Align = 'C'; Bold = $true; Size = 13; Unlock = $true }
    Set-Value $ws.Range('G5') '通年'
    foreach ($a in 'C5:D5', 'G5:H5') { foreach ($e in 7..10) { $b = $ws.Range($a).Borders.Item($e); $b.LineStyle = 1; $b.Color = Get-C 'InputLine' } }
    Add-List $ws.Range('C5') '=一覧_年度' '年度' '一覧から選んでください。'
    Add-List $ws.Range('G5') '=一覧_月' '月' '一覧から選んでください。'
    Set-Cell $ws 'J5:P5' $null @{ Merge = $true; Fg = 'Sub'; Indent = 1 }
    $ws.Range('J5').Formula = "=`"表示期間：`"&TEXT(${Calc}B18,`"yyyy年m月`")&IF(選択_月位置=0,`"〜`"&TEXT(${Calc}B19,`"yyyy年m月`"),`"`")&IF(選択_最終位置=0,`"（データがありません）`",IF(AND(選択_月位置=0,選択_最終位置<12),`"（データは`"&INDEX(一覧_月,選択_最終位置+1)&`"まで）`",`"`"))"

    # 入力チェックの結果
    $ws.Rows.Item(6).RowHeight = 22
    Set-Cell $ws 'B6:P6' $null @{ Merge = $true; Indent = 1; Size = 9; Bg = 'Card' }
    $ws.Range('B6').Formula = "=`"入力チェック： `"&IF(${Calc}B41=0,`"問題ありません`",IF(${Calc}B33>0,`"売上エラー`"&${Calc}B33&`"件（集計対象外）　`",`"`")&IF(${Calc}B34>0,`"経費エラー`"&${Calc}B34&`"件（集計対象外）　`",`"`")&IF(${Calc}B35>0,`"売上の要確認`"&${Calc}B35&`"件　`",`"`")&IF(${Calc}B36>0,`"経費の要確認`"&${Calc}B36&`"件　`",`"`")&IF(${Calc}B40>0,`"設定・マスタのエラー`"&${Calc}B40&`"件　`",`"`")&IF(ABS(${Calc}B37)+ABS(${Calc}B38)+ABS(${Calc}B39)>0,`"集計の不一致があります　`",`"`")&`"→ 各シートの「判定」「チェック」列を確認してください`")"
    Add-Rule $ws.Range('B6:P6') "=${Calc}`$B`$41=2" @{ Bg = 'ErrBg'; Fg = 'ErrText' }
    Add-Rule $ws.Range('B6:P6') "=${Calc}`$B`$41=1" @{ Bg = 'WarnBg'; Fg = 'WarnText' }
    Add-Rule $ws.Range('B6:P6') "=${Calc}`$B`$41=0" @{ Fg = 'OkText' }
    $ws.Rows.Item(7).RowHeight = 8

    # カード
    $cards = @(
        @('B', 'C', 'D', '売上', 27, 'Blue', $true, $Fmt.YenCard, $Fmt.Change),
        @('F', 'G', 'H', '経費', 28, 'Sky', $false, $Fmt.YenCard, $Fmt.Change),
        @('J', 'K', 'L', '利益', 29, 'Navy', $true, $Fmt.YenCard, $Fmt.Change),
        @('N', 'O', 'P', '利益率', 30, 'Navy', $true, $Fmt.Pct, $Fmt.Point)
    )
    foreach ($c in $cards) {
        $a, $m, $z, $label, $r, $color, $good, $vf, $cf = $c
        Set-Cell $ws "${a}8:${z}11" $null @{ Bg = 'Card' }
        $b = $ws.Range("${a}8:${a}11").Borders.Item(7); $b.LineStyle = 1; $b.Weight = 4; $b.Color = Get-C $color
        Set-Cell $ws "${a}8" $label @{ Fg = 'Sub'; Bold = $true; Indent = 1; Size = 11 }
        Set-Cell $ws "${a}9:${z}9" $null @{ Merge = $true; Align = 'L'; Indent = 1; Size = 22; Bold = $true; Fg = 'Navy'; Fmt = $vf }
        $ws.Range("${a}9").ShrinkToFit = $true
        $ws.Range("${a}9").Formula = "=${Calc}B$r"
        $ws.Range("${a}10").Formula = "=`"前月比`"&IF(AND(選択_月位置=0,選択_最終位置>0),`"（`"&INDEX(一覧_月,選択_最終位置+1)&`"）`",`"`")"
        $ws.Range("${a}11").Formula = "=IF(選択_月位置=0,`"前年同期比`",`"前年同月比`")"
        Set-Style $ws.Range("${a}10:${a}11") @{ Fg = 'Sub'; Size = 9; Indent = 1 }
        $ws.Range("${z}10").Formula = "=${Calc}G$r"; $ws.Range("${z}11").Formula = "=${Calc}H$r"
        Set-Style $ws.Range("${z}10:${z}11") @{ Align = 'R'; Bold = $true; Fmt = $cf; Indent = 1 }
        Add-ChangeColor $ws.Range("${z}10:${z}11") "${z}10" $good
    }
    foreach ($p in @(@(8, 24), @(9, 38), @(10, 20), @(11, 22), @(12, 10))) { $ws.Rows.Item($p[0]).RowHeight = $p[1] }

    # グラフ
    $period = "IF(選択_月位置=0,選択_年度&`"年度 通年`",TEXT(${Calc}B18,`"yyyy年m月`"))"
    $panels = @(
        @('B', 'H', 13, "=`"売上推移（`"&選択_年度&`"年度と前年度、円）`""),
        @('J', 'P', 13, "=`"経費内訳（`"&$period&`"、円）`""),
        @('B', 'H', 30, "=`"利益推移（`"&選択_年度&`"年度、円）`""),
        @('J', 'P', 30, "=`"取引先別売上（`"&$period&`"、円）`"")
    )
    foreach ($p in $panels) {
        Set-Cell $ws "$($p[0])$($p[2]):$($p[1])$($p[2])" $null @{ Bottom = 'Navy'; Height = 24 }
        Set-Cell $ws "$($p[0])$($p[2])" $p[3] @{ Bold = $true; Size = 11; Fg = 'Navy' }
    }
    foreach ($r in (14..28) + (31..45)) { $ws.Rows.Item($r).RowHeight = 15 }
    $ws.Rows.Item(29).RowHeight = 8

    $c1 = Add-Chart $ws 'B14:H28' 51 '売上推移グラフ' '選択年度と前年度の月別売上を並べた縦棒グラフ'
    Add-Series $c1 "=${Calc}`$BK`$2" 'BI3:BI14' 'BK3:BK14' 'Pale' | Out-Null
    Add-Series $c1 "=${Calc}`$BJ`$2" 'BI3:BI14' 'BJ3:BJ14' 'Blue' | Out-Null
    $c1.ChartGroups(1).GapWidth = 60; $c1.ChartGroups(1).Overlap = -5
    $c1.HasLegend = $true; $c1.Legend.Position = -4160; $c1.Legend.Font.Size = 9
    Format-ValueAxis $c1

    $c2 = Add-Chart $ws 'J14:P28' 57 '経費内訳グラフ' '選択期間の経費をカテゴリ別に大きい順で並べた横棒グラフ'
    Add-Series $c2 '経費' 'BN3:BN10' 'BO3:BO10' 'Sky' | Out-Null
    Format-RankChart $c2

    $c3 = Add-Chart $ws 'B31:H45' 51 '利益推移グラフ' '選択年度の月別利益の縦棒グラフ。赤字の月は赤で表示'
    $s = Add-Series $c3 '利益' 'BI3:BI14' 'BL3:BL14' 'Navy'
    $s.InvertIfNegative = $true; $s.InvertColor = Get-C 'ErrText'
    $c3.ChartGroups(1).GapWidth = 80; $c3.HasLegend = $false
    Format-ValueAxis $c3
    $c3.Axes(1).TickLabelPosition = -4134    # 赤字のときも月名を下端に置く

    $c4 = Add-Chart $ws 'J31:P45' 57 '取引先別売上グラフ' '選択期間の売上を取引先別に大きい順で並べた横棒グラフ'
    Add-Series $c4 '売上' 'BQ3:BQ10' 'BR3:BR10' 'Blue' | Out-Null
    Format-RankChart $c4

    Set-Cell $ws 'B46' '増減率は「当期 ÷ 比較期間 − 1」。通年表示の前年同期比は、データがある最終月までの同じ月数どうしの比較です。比較できないときは「—」と表示します。' @{ Fg = 'Sub'; Size = 8 }
    Set-Print $ws "='$($Sheets.Dashboard)'!`$B`$2:`$P`$46" $true 1
    $ws.Activate(); [void]$ws.Range('C5').Select()
    Protect-Sheet $ws
}

function Add-Chart($ws, [string]$area, [int]$type, [string]$name, [string]$alt) {
    $r = $ws.Range($area)
    $o = $ws.ChartObjects().Add($r.Left, $r.Top + 3, $r.Width, $r.Height - 4)
    $o.Name = $name; $o.Placement = 1
    $c = $o.Chart; $c.ChartType = $type
    while ($c.SeriesCollection().Count -gt 0) { [void]$c.SeriesCollection(1).Delete() }
    $c.HasTitle = $false; $c.PlotVisibleOnly = $false
    $c.ChartArea.Format.Line.Visible = 0
    $c.ChartArea.Font.Name = $FontName; $c.ChartArea.Font.Size = 9; $c.ChartArea.Font.Color = Get-C 'Sub'
    $ws.Shapes.Item($name).AlternativeText = $alt
    $c
}

function Add-Series($chart, [string]$name, [string]$x, [string]$y, [string]$color) {
    $calc = $chart.Parent.Parent.Parent.Worksheets.Item($Sheets.Calc)
    $s = $chart.SeriesCollection().NewSeries()
    $s.Name = $name; $s.Values = $calc.Range($y); $s.XValues = $calc.Range($x)
    $s.Format.Fill.ForeColor.RGB = Get-C $color
    $chart.HasTitle = $true; $chart.HasTitle = $false    # 系列を追加すると自動でタイトルが付くため、明示的に消す
    $s
}

function Format-ValueAxis($c) {
    $v = $c.Axes(2); $v.HasMajorGridlines = $true
    $v.MajorGridlines.Format.Line.ForeColor.RGB = Get-C 'Line'; $v.MajorGridlines.Format.Line.Weight = 0.5
    $v.Format.Line.Visible = 0; $v.TickLabels.NumberFormat = '#,##0'
    $c.Axes(1).Format.Line.ForeColor.RGB = Get-C 'Line'
}

function Format-RankChart($c) {
    $c.HasLegend = $false; $c.ChartGroups(1).GapWidth = 45
    $c.Axes(1).ReversePlotOrder = $true; $c.Axes(1).Format.Line.ForeColor.RGB = Get-C 'Line'
    $c.Axes(1).TickLabelPosition = -4134
    $c.Axes(2).HasMajorGridlines = $false; [void]$c.Axes(2).Delete()
    $s = $c.SeriesCollection(1); $s.HasDataLabels = $true
    $s.DataLabels().NumberFormat = "#,##0;-#,##0;;"; $s.DataLabels().Position = 2
    $c.PlotArea.Width = $c.ChartArea.Width * 0.88    # 棒の右側に金額ラベルの余白を残す
}
