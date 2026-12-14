# 計算シート (非表示)。すべての集計はここを経由する
#   A:B   設定値・選択条件   A25:H30 カード用の指標   A33:B41 点検結果
#   D:Q   年度別 (10 行)     T:U     月の選択肢
#   W:AK  月別 (120 行)      AM:AV   取引先別 (100 件+未登録)
#   AX:BG カテゴリ別 (30 件+未登録)  BI:BR グラフ用

function Build-Calc($wb) {
    $ws = $wb.Worksheets.Item($Sheets.Calc)
    Initialize-Sheet $ws @(24, 14)
    $cfg = "'$($Sheets.Config)'"; $dash = "'$($Sheets.Dashboard)'"
    $f = $Layout.CalcFirst; $yl = $f + $Layout.Years - 1; $ml = $f + $Layout.Months - 1
    Set-Cell $ws 'A1' '内部計算用シートです。編集しないでください。' @{ Bold = $true; Fg = 'Navy' }

    # --- 設定値 (不正値・空欄でも集計全体が壊れないよう既定値に補正) と選択条件 ---
    $params = @(
        @(2, '【設定値】', $null),
        @(3, '集計開始年度', "=IF(IFERROR(AND(ISNUMBER($cfg!C7),$cfg!C7>=2000,$cfg!C7<=2080),FALSE),INT($cfg!C7),2024)"),
        @(4, '年度の開始月', "=IF(IFERROR(AND(ISNUMBER($cfg!C8),$cfg!C8>=1,$cfg!C8<=12),FALSE),INT($cfg!C8),1)"),
        @(5, '集計開始日', '=DATE(B3,B4,1)'),
        @(6, '集計終了日', "=EDATE(B5,$($Layout.Months))-1"),
        @(7, '売上の要確認金額', "=IF(ISNUMBER($cfg!C10),$cfg!C10,9.99E+307)"),
        @(8, '経費の要確認金額', "=IF(ISNUMBER($cfg!C11),$cfg!C11,9.99E+307)"),
        @(9, '【選択条件】', $null),
        @(10, '選択年度', "=IF(COUNTIF(D${f}:D$yl,$dash!C5)=1,$dash!C5,MAX(B3,SUMPRODUCT(MAX((F${f}:F$yl>0)*D${f}:D$yl))))"),
        @(11, '選択月の位置 (0=通年)', "=IFERROR(MATCH($dash!G5,T${f}:T15,0)-1,0)"),
        @(12, '年度先頭の月番号', '=(B10-B3)*12+1'),
        @(13, '年度内の最終データ月', "=INDEX(E${f}:E$yl,B10-B3+1)"),
        @(14, '表示期間の開始', '=B12+MAX(B11,1)-1'),
        @(15, '表示期間の終了', '=IF(B11=0,B12+11,B14)'),
        @(16, '直近月・比較の終了', '=IF(B11=0,B12+MAX(B13,1)-1,B14)'),
        @(18, '表示期間の開始日', '=EDATE(B5,B14-1)'),
        @(19, '表示期間の終了月初', '=EDATE(B5,B15-1)'),
        @(20, '年度の開始日', '=EDATE(B5,B12-1)'),
        @(21, '年度の終了月初', '=EDATE(B20,11)'),
        @(22, '前年同期の開始日', '=EDATE(B20,-12)'),
        @(23, '前年同期の終了月初', '=EDATE(B22,MAX(B13,1)-1)')
    )
    foreach ($p in $params) {
        Set-Value $ws.Range("A$($p[0])") $p[1]
        if ($p[2]) { $ws.Range("B$($p[0])").Formula = $p[2] }
    }
    foreach ($a in 'B5:B6', 'B18:B23') { $ws.Range($a).NumberFormat = $Fmt.Date }

    # --- 月の選択肢 (年度の開始月から並べる) ---
    Set-Head $ws 'T2' @('月の選択肢', '月')
    Set-Value $ws.Range('T3') '通年'; Set-Value $ws.Range('U3') 0
    $ws.Range('U4:U15').Formula = '=MOD(設定_開始月+ROW()-5,12)+1'
    $ws.Range('T4:T15').Formula = '=U4&"月"'

    # --- 月別 120 か月 ---
    Set-Head $ws 'W2' @('月番号', '年月', '年度', '年度内位置', '売上', '経費', '利益', '件数', '利益率', '売上前月比', '売上前年比', '経費前月比', '経費前年比', '利益前年差', '表示')
    $m = @{
        W = "=ROW()-$($f-1)"
        X = "=EDATE(設定_開始日,W$f-1)"
        Y = "=設定_開始年度+INT((W$f-1)/12)"
        Z = "=MOD(W$f-1,12)+1"
        AA = "=SUMIFS(売上_金額,売上_年月,X$f)"
        AB = "=SUMIFS(経費_金額,経費_年月,X$f)"
        AC = "=AA$f-AB$f"
        AD = "=COUNTIF(売上_年月,X$f)+COUNTIF(経費_年月,X$f)"
        AE = "=IF(AA$f>0,AC$f/AA$f,`"—`")"
        AK = "=Z$f<=INDEX(E`$${f}:E`$$yl,Y$f-設定_開始年度+1)"
    }
    foreach ($k in $m.Keys) { $ws.Range("$k${f}:$k$ml").Formula = $m[$k] }
    # 比較対象の月に 1 件もデータがない、または 0 以下なら「—」
    $ratio = { param($col, $back) "=IF(OR(NOT(AK$f),W$f<=$back),`"—`",IF(INDEX(AD`$${f}:AD`$$ml,MAX(W$f-$back,1))=0,`"—`",IF(INDEX($col`$${f}:$col`$$ml,MAX(W$f-$back,1))<=0,`"—`",$col$f/INDEX($col`$${f}:$col`$$ml,MAX(W$f-$back,1))-1)))" }
    $ws.Range("AF${f}:AF$ml").Formula = & $ratio 'AA' 1
    $ws.Range("AG${f}:AG$ml").Formula = & $ratio 'AA' 12
    $ws.Range("AH${f}:AH$ml").Formula = & $ratio 'AB' 1
    $ws.Range("AI${f}:AI$ml").Formula = & $ratio 'AB' 12
    $ws.Range("AJ${f}:AJ$ml").Formula = "=IF(OR(NOT(AK$f),W$f<=12),`"—`",IF(INDEX(AD`$${f}:AD`$$ml,MAX(W$f-12,1))=0,`"—`",AC$f-INDEX(AC`$${f}:AC`$$ml,MAX(W$f-12,1))))"
    $ws.Range("X${f}:X$ml").NumberFormat = $Fmt.Month

    # --- 年度別。前年比は「データがある最終月まで」の同じ月どうしで比べる ---
    Set-Head $ws 'D2' @('年度', '最終データ月', '件数', '売上', '経費', '利益', '利益率', '前年同期売上', '前年同期経費', '前年同期利益', '前年同期件数', '売上前年比', '経費前年比', '利益前年差')
    $rg = { param($c) "$c`$${f}:$c`$$ml" }
    $prev = { param($c) "=SUMIFS($(& $rg $c),$(& $rg 'Y'),D$f-1,$(& $rg 'Z'),`"<=`"&E$f)" }
    $y = @{
        D = "=設定_開始年度+ROW()-$f"
        E = "=SUMPRODUCT(MAX(($(& $rg 'Y')=D$f)*($(& $rg 'AD')>0)*$(& $rg 'Z')))"
        F = "=SUMIFS($(& $rg 'AD'),$(& $rg 'Y'),D$f)"
        G = "=SUMIFS($(& $rg 'AA'),$(& $rg 'Y'),D$f)"
        H = "=SUMIFS($(& $rg 'AB'),$(& $rg 'Y'),D$f)"
        I = "=G$f-H$f"; J = "=IF(G$f>0,I$f/G$f,`"—`")"
        K = & $prev 'AA'; L = & $prev 'AB'; M = "=K$f-L$f"; N = & $prev 'AD'
        O = "=IF(OR(F$f=0,N$f=0,K$f<=0),`"—`",G$f/K$f-1)"
        P = "=IF(OR(F$f=0,N$f=0,L$f<=0),`"—`",H$f/L$f-1)"
        Q = "=IF(OR(F$f=0,N$f=0),`"—`",I$f-M$f)"
    }
    foreach ($k in $y.Keys) { $ws.Range("$k${f}:$k$yl").Formula = $y[$k] }

    # --- 取引先別・カテゴリ別 ---
    Add-EntityBlock $ws '売上' '取引先' $Sheets.Clients $Layout.ClientRows @('AM', 'AN', 'AO', 'AP', 'AQ', 'AR', 'AS', 'AT', 'AU', 'AV')
    Add-EntityBlock $ws '経費' 'カテゴリ' $Sheets.Cats $Layout.CatRows @('AX', 'AY', 'AZ', 'BA', 'BB', 'BC', 'BD', 'BE', 'BF', 'BG')

    # --- カード用の指標 ---
    Set-Head $ws 'A25' @('指標', '表示期間', '直近月', '前月', '当年(同期間)', '前年(同期間)', '前月比', '前年比')
    $mi = & $rg 'W'
    $r = 26
    foreach ($q in @(@('件数', 'AD'), @('売上', 'AA'), @('経費', 'AB'))) {
        $c = & $rg $q[1]
        Set-Value $ws.Range("A$r") $q[0]
        $ws.Range("B$r").Formula = "=SUMIFS($c,$mi,`">=`"&`$B`$14,$mi,`"<=`"&`$B`$15)"
        $ws.Range("C$r").Formula = "=SUMIFS($c,$mi,`$B`$16)"
        $ws.Range("D$r").Formula = "=SUMIFS($c,$mi,`$B`$16-1)"
        $ws.Range("E$r").Formula = "=SUMIFS($c,$mi,`">=`"&`$B`$14,$mi,`"<=`"&`$B`$16)"
        $ws.Range("F$r").Formula = "=SUMIFS($c,$mi,`">=`"&`$B`$14-12,$mi,`"<=`"&`$B`$16-12)"
        $r++
    }
    Set-Value $ws.Range('A29') '利益'; $ws.Range('B29:F29').Formula = '=B27-B28'
    Set-Value $ws.Range('A30') '利益率'; $ws.Range('B30:F30').Formula = '=IF(B27>0,B29/B27,"—")'
    $ws.Range('G27:G29').Formula = '=IF(OR(C$26=0,D$26=0,D27<=0),"—",C27/D27-1)'
    $ws.Range('H27:H29').Formula = '=IF(OR(E$26=0,F$26=0,F27<=0),"—",E27/F27-1)'
    $ws.Range('G30').Formula = '=IF(COUNT(C30:D30)<2,"—",(C30-D30)*100)'
    $ws.Range('H30').Formula = '=IF(COUNT(E30:F30)<2,"—",(E30-F30)*100)'

    # --- 点検 ---
    Set-Head $ws 'A32' @('点検', '結果')
    $checks = @(
        @(33, '売上エラー件数', '=COUNTIF(売上_判定,"エラー*")'),
        @(34, '経費エラー件数', '=COUNTIF(経費_判定,"エラー*")'),
        @(35, '売上要確認件数', '=COUNTIF(売上_判定,"要確認*")'),
        @(36, '経費要確認件数', '=COUNTIF(経費_判定,"要確認*")'),
        @(37, '売上の差額 (入力−月別)', "=ROUND(SUM(売上_金額)-SUM(AA${f}:AA$ml),2)"),
        @(38, '経費の差額 (入力−月別)', "=ROUND(SUM(経費_金額)-SUM(AB${f}:AB$ml),2)"),
        @(39, '内訳の差額 (取引先・カテゴリ)', "=ROUND(ABS(SUM(AQ${f}:AQ$($f+$Layout.ClientRows))-B27)+ABS(SUM(BB${f}:BB$($f+$Layout.CatRows))-B28),2)"),
        @(40, '設定・マスタのエラー', "=COUNTIF($cfg!E6:E11,`"エラー*`")+COUNTIF('$($Sheets.Clients)'!G$($Layout.MasterFirst):G$($Layout.ClientLast),`"エラー*`")+COUNTIF('$($Sheets.Cats)'!G$($Layout.MasterFirst):G$($Layout.CatLast),`"エラー*`")"),
        @(41, '状態 (0=正常 1=要確認 2=エラー)', '=IF(OR(B33+B34+B40>0,B37<>0,B38<>0,B39<>0),2,IF(B35+B36>0,1,0))')
    )
    foreach ($c in $checks) { Set-Value $ws.Range("A$($c[0])") $c[1]; $ws.Range("B$($c[0])").Formula = $c[2] }

    # --- グラフ用 ---
    Set-Head $ws 'BI2' @('月', '当年売上', '前年売上', '利益')
    $ws.Range('BJ2').Formula = '=選択_年度&"年度"'; $ws.Range('BK2').Formula = '=(選択_年度-1)&"年度"'    # グラフの凡例に使う
    $ws.Range('BI3:BI14').Formula = '=T4'
    $ws.Range('BJ3:BJ14').Formula = "=INDEX($(& $rg 'AA'),`$B`$12+ROW()-3)"
    $ws.Range('BK3:BK14').Formula = "=IF(`$B`$12<=12,0,INDEX($(& $rg 'AA'),MAX(`$B`$12+ROW()-15,1)))"
    $ws.Range('BL3:BL14').Formula = "=INDEX($(& $rg 'AC'),`$B`$12+ROW()-3)"
    Add-TopBlock $ws 'BN' 'BO' 'カテゴリ' @('AY', 'BB', 'BG') ($f + $Layout.CatRows)
    Add-TopBlock $ws 'BQ' 'BR' '取引先' @('AN', 'AQ', 'AV') ($f + $Layout.ClientRows)
    $ws.Columns.AutoFit() | Out-Null
    $ws.Columns.Item(1).ColumnWidth = 30
    $ws.Columns.Item(2).ColumnWidth = 16
}

function Set-Head($ws, [string]$addr, [string[]]$labels) {
    $r = $ws.Range($addr).Resize(1, $labels.Count)
    for ($i = 0; $i -lt $labels.Count; $i++) { Set-Value $r.Cells.Item(1, $i + 1) $labels[$i] }
    Set-Style $r @{ Bg = 'Navy'; Fg = 'White'; Bold = $true }
}

function Add-EntityBlock($ws, [string]$kind, [string]$noun, [string]$master, [int]$rows, [string[]]$c) {
    # 列: 番号, 名前, 年度計, 前年同期計, 表示期間計, 件数, 並べ替えキー(年度), 同(期間), 順位→行(年度), 同(期間)
    $f = $Layout.CalcFirst; $l = $f + $rows     # 最終行は未登録分 (番号 0)
    Set-Head $ws "$($c[0])2" @('番号', $noun, '年度計', '前年同期計', '表示期間計', '件数', 'キー(年度)', 'キー(期間)', '順位(年度)', '順位(期間)')
    $n, $name, $fy, $pv, $pd, $cnt, $k1, $k2, $s1, $s2 = $c
    $ws.Range("$n${f}:$n$l").Formula = "=IF(ROW()=$l,0,ROW()-$($f-1))"
    $ws.Range("$name${f}:$name$l").Formula = "=IF($n$f=0,`"（未登録）`",INDEX('$master'!`$C`$$($Layout.MasterFirst):`$C`$$($Layout.MasterFirst+$rows-1),$n$f)&`"`")"
    $sum = { param($a, $b) "=SUMIFS($($kind)_金額,$($kind)_番号,$n$f,$($kind)_年月,`">=`"&$a,$($kind)_年月,`"<=`"&$b)" }
    $ws.Range("$fy${f}:$fy$l").Formula = & $sum '$B$20' '$B$21'
    $ws.Range("$pv${f}:$pv$l").Formula = & $sum '$B$22' '$B$23'
    $ws.Range("$pd${f}:$pd$l").Formula = & $sum '$B$18' '$B$19'
    $ws.Range("$cnt${f}:$cnt$l").Formula = "=COUNTIFS($($kind)_番号,$n$f,$($kind)_年月,`">=`"&`$B`$20,$($kind)_年月,`"<=`"&`$B`$21)+COUNTIFS($($kind)_番号,$n$f,$($kind)_年月,`">=`"&`$B`$22,$($kind)_年月,`"<=`"&`$B`$23)"
    # 同額でも順位が重ならないよう、行番号に応じた微小値を引く
    $ws.Range("$k1${f}:$k1$l").Formula = "=IF($cnt$f=0,`"`",$fy$f-ROW()/1000000)"
    $ws.Range("$k2${f}:$k2$l").Formula = "=IF($pd$f=0,`"`",$pd$f-ROW()/1000000)"
    $ws.Range("$s1${f}:$s1$l").Formula = "=IFERROR(MATCH(LARGE($k1`$${f}:$k1`$$l,ROW()-$($f-1)),$k1`$${f}:$k1`$$l,0),`"`")"
    $ws.Range("$s2${f}:$s2$l").Formula = "=IFERROR(MATCH(LARGE($k2`$${f}:$k2`$$l,ROW()-$($f-1)),$k2`$${f}:$k2`$$l,0),`"`")"
}

function Add-TopBlock($ws, [string]$nameCol, [string]$valCol, [string]$noun, [string[]]$src, [int]$last) {
    # 上位 7 件 + その他 (8 件以下なら全件)
    $f = $Layout.CalcFirst
    $name, $val, $sort = $src | ForEach-Object { "`$$_`$${f}:`$$_`$$last" }
    $s = "`$$($src[2])$f"
    Set-Head $ws "${nameCol}2" @($noun, '金額')
    $ws.Range("${nameCol}3:${nameCol}10").Formula = "=IF(AND(ROW()=10,COUNT($sort)>8),`"その他`",IF($s=`"`",`"`",INDEX($name,$s)))"
    $ws.Range("${valCol}10").Formula = "=IF(COUNT($sort)>8,SUM($val)-SUM(${valCol}3:${valCol}9),IF(`$$($src[2])10=`"`",0,INDEX($val,`$$($src[2])10)))"
    $ws.Range("${valCol}3:${valCol}9").Formula = "=IF($s=`"`",0,INDEX($val,$s))"
}
