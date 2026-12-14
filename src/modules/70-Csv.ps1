# CSV取込シート: 見出しや列の並びが違う CSV を、入力シートの並びに変換する
#   B:K 貼り付け欄 / M:R 変換結果と判定 / T:AB 計算用

function Build-Csv($wb, $options) {
    $ws = $wb.Worksheets.Item($Sheets.Csv)
    $h = $Layout.CsvHeader; $f = $Layout.CsvFirst; $l = $Layout.CsvLast
    Initialize-Sheet $ws (@(2, 14, 24, 22) + @(13) * 7 + @(2, 13, 22, 34, 13, 16, 32, 2) + @(11) * 9)
    Add-Title $ws 'CSV取込' '列の並びや見出しが違う CSV を、入力シートの形に変換します。' 'R'
    $hdr = "`$B`$${h}:`$K`$$h"; $isExp = '$C$5="経費"'

    Set-Cell $ws 'B5' '取込先' @{ Bold = $true; Align = 'C'; Height = 24 }
    Set-Cell $ws 'C5' '売上' @{ Bg = 'Input'; Align = 'C'; Bold = $true; Size = 12 }
    Add-List $ws.Range('C5') '売上,経費' '取込先' '売上か経費を選んでください。'

    # 列の対応付け
    Add-Header $ws 'B6:E6' @('項目', '使用する列（自動判定）', '手動で指定（任意）', '列番号')
    $keys = @(
        @('日付', '"日付","年月日","取引日","売上日","支払日","計上日","発生日","請求日","利用日"', $null),
        @($null, '"取引先","取引先名","顧客名","顧客","得意先","得意先名","請求先","会社名"', '"カテゴリ","カテゴリ名","経費カテゴリ","勘定科目","科目","費目","分類"'),
        @('内容', '"内容","案件・内容","支払先・内容","摘要","件名","案件名","品目","商品名","詳細"', $null),
        @('金額', '"金額","金額（円）","税込金額","合計金額","請求金額","売上金額","支払金額","合計"', $null),
        @('備考', '"備考","メモ","コメント"', $null)
    )
    $auto = { param($list) "IFERROR(AGGREGATE(15,6,MATCH({$list},$hdr,0),1),0)" }
    for ($i = 0; $i -lt 5; $i++) {
        $r = 7 + $i
        if ($keys[$i][0]) { Set-Cell $ws "B$r" $keys[$i][0] } else { $ws.Range("B$r").Formula = "=IF($isExp,`"カテゴリ`",`"取引先`")" }
        $find = $(if ($keys[$i][2]) { "IF($isExp,$(& $auto $keys[$i][2]),$(& $auto $keys[$i][1]))" } else { & $auto $keys[$i][1] })
        $ws.Range("E$r").Formula = "=IF(LEN(D$r)>0,IFERROR(MATCH(D$r,$hdr,0),0),$find)"
        $ws.Range("C$r").Formula = "=IF(COUNTA($hdr)=0,`"—`",IF(E$r=0,`"$(if ($i -in 2, 4) { '（なし・任意）' } else { '見つかりません' })`",INDEX($hdr,E$r)))"
    }
    Set-Style $ws.Range('B7:E11') @{ Bg = 'Calc'; Align = 'C'; Bottom = 'Line'; Height = 22 }
    Set-Style $ws.Range('D7:D11') @{ Bg = 'Input' }
    Add-List $ws.Range('D7:D11') "=$hdr" '列の指定' '貼り付けた CSV の見出しから選んでください。'
    Add-Rule $ws.Range('C7:C11') '=C7="見つかりません"' @{ Bg = 'ErrBg'; Fg = 'ErrText' }

    # 手順と移動リンク
    $last = "IFERROR(MATCH(9.99E+307,`$Y`$${f}:`$Y`$$l),0)"
    $next = "IF($isExp,IFERROR(MATCH(9.99E+307,経費_集計日),0),IFERROR(MATCH(9.99E+307,売上_集計日),0))"
    $dest = "IF($isExp,`"$($Sheets.Expense)`",`"$($Sheets.Sales)`")"
    Set-Cell $ws 'G6:K6' $null @{ Bg = 'Navy'; Fg = 'White'; Bold = $true }
    Set-Cell $ws 'G6' '手順' @{ Indent = 1 }
    Set-Cell $ws 'G7' '1. 左の「取込先」で売上か経費を選ぶ'
    Set-Cell $ws 'G8' "2. CSV を Excel で開き、見出しごとコピーして B$h に貼り付ける"
    Set-Cell $ws 'G9' '3. 右側の「判定」を確認し、必要なら貼り付け欄を直す'
    $ws.Range('G10').Formula = "=IF($last=0,`"4. 変換結果をコピーする`",HYPERLINK(`"#'$($Sheets.Csv)'!M${f}:Q`"&($($f-1)+$last),`"4. ここを押して変換結果を選択し、Ctrl+C でコピー`"))"
    $ws.Range('G11').Formula = "=HYPERLINK(`"#'`"&$dest&`"'!B`"&MIN($($Layout.InputLast),$($Layout.InputFirst)+$next),`"5. ここを押して`"&$dest&`"へ移動し、値だけ貼り付け`")"
    $ws.Range('G12').Formula = "=HYPERLINK(`"#'$($Sheets.Csv)'!B${h}:K$l`",`"6. 終わったらここを押して Delete キーで消す`")"
    Set-Style $ws.Range('G7:K12') @{ Bg = 'Card' }
    Set-Style $ws.Range('G10:G12') @{ Fg = 'Blue'; Bold = $true }
    $ws.Rows.Item(12).RowHeight = 22

    # 状態
    Set-Cell $ws 'M6:R6' $null @{ Bg = 'Navy'; Fg = 'White'; Bold = $true }
    Set-Cell $ws 'M6' '取込状況' @{ Indent = 1 }
    $i = 7
    foreach ($s in @(
        @('変換した行', "=COUNT(`$Y`$${f}:`$Y`$$l)"),
        @('エラー', "=COUNTIF(`$R`$${f}:`$R`$$l,`"エラー*`")"),
        @('要確認', "=COUNTIF(`$R`$${f}:`$R`$$l,`"要確認*`")"),
        @('金額の合計', "=SUM(`$AB`$${f}:`$AB`$$l)"))) {
        Set-Cell $ws "M$i" $s[0] @{ Fg = 'Sub'; Indent = 1 }
        Set-Cell $ws "N$i" $s[1] @{ Bold = $true; Align = 'R'; Fmt = $(if ($i -eq 10) { $Fmt.YenCard } else { '#,##0"件"' }) }
        $i++
    }
    $ws.Range('M11').Formula = ("=IF(COUNTA($hdr)=0,`"CSV がまだ貼り付けられていません。`"," +
        "IF(AND(COUNTA(`$C`$${h}:`$K`$$h)=0,ISNUMBER(FIND(`",`",`$B`$$h))),`"1 列に貼り付けられています。「データ」→「区切り位置」で、カンマ区切りに分けてください。`"," +
        "IF(OR(E7=0,E8=0,E10=0),`"見つからない列があります。「手動で指定」で選んでください。`"," +
        "IF(COUNTA(`$B`$$($l+1):`$K`$$($l+4000))>0,`"$('{0:N0}' -f $Layout.CsvRows) 行を超えた分は変換されません。分けて取り込んでください。`"," +
        "IF($next+$last>$($Layout.InputRows),`"入力シートの空き行が足りません。`"," +
        "IF(N8>0,`"エラーの行は集計されません。CSV を直してから取り込むことをおすすめします。`",`"取り込めます。`"))))))")
    Set-Style $ws.Range('M7:R11') @{ Bg = 'Card' }
    Set-Style $ws.Range('M11') @{ Bold = $true; Indent = 1; Fg = 'Navy' }
    Add-Rule $ws.Range('N8') '=N8>0' @{ Bg = 'ErrBg'; Fg = 'ErrText' }
    Add-Rule $ws.Range('N9') '=N9>0' @{ Bg = 'WarnBg'; Fg = 'WarnText' }

    # 貼り付け欄
    Set-Cell $ws "B$($h-1)" "▼ CSV の貼り付け欄（1 行目は見出し、データは $('{0:N0}' -f $Layout.CsvRows) 行まで）" @{ Bold = $true; Fg = 'Navy' }
    Set-Cell $ws "M$($h-1)" '▼ 変換結果（自動計算。入力シートと同じ並び）' @{ Bold = $true; Fg = 'Navy' }
    Set-Style $ws.Range("B${h}:K$l") @{ Bg = 'Input'; Bottom = 'Line' }
    Set-Style $ws.Range("B${h}:K$h") @{ Bold = $true; Align = 'C' }
    Add-Header $ws "M${h}:R$h" @('日付', '', '内容', '金額（円）', '備考', '判定')
    $ws.Range("N$h").Formula = '=$B$8'
    Add-Header $ws "T${h}:AB$h" @('元の日付', '元の名前', '元の内容', '元の金額', '元の備考', '集計日', '年月', '番号', '集計金額')

    $i = 0
    foreach ($c in 'T', 'U', 'V', 'W', 'X') {
        $cell = "INDEX(`$B:`$K,ROW(),MAX(1,`$E`$$(7+$i)))"
        $ws.Range("$c${f}:$c$l").Formula = "=IF(`$E`$$(7+$i)=0,`"`",IFERROR(IF($cell=`"`",`"`",$cell),`"`"))"; $i++
    }
    $master = { param($x) "IF($isExp,$(Get-MasterExpr $x '範囲_カテゴリ'),$(Get-MasterExpr $x '範囲_取引先'))" }
    $ws.Range("Y${f}:Y$l").Formula = "=IF(COUNTA(INDEX(`$B:`$K,ROW(),0))=0,`"`",$(Get-DateExpr "T$f"))"
    $ws.Range("Z${f}:Z$l").Formula = "=IF(Y$f=`"`",`"`",IF(AND(Y$f>=設定_開始日,Y$f<=設定_終了日),Y$f-DAY(Y$f)+1,0))"
    $ws.Range("AA${f}:AA$l").Formula = "=IF(Y$f=`"`",`"`",$(& $master "U$f"))"
    $ws.Range("AB${f}:AB$l").Formula = "=IF(Y$f=`"`",`"`",$(Get-AmountExpr "W$f"))"
    $ws.Range("M${f}:M$l").Formula = "=IF(Y$f=`"`",`"`",IF(Y$f=0,T$f,Y$f))"
    $ws.Range("N${f}:N$l").Formula = "=IF(Y$f=`"`",`"`",IF(AA$f=0,U$f,IF($isExp,INDEX(範囲_カテゴリ,AA$f),INDEX(範囲_取引先,MIN(AA$f,$($Layout.ClientRows))))))"
    $ws.Range("O${f}:O$l").Formula = "=IF(Y$f=`"`",`"`",V$f)"
    $ws.Range("P${f}:P$l").Formula = "=IF(Y$f=`"`",`"`",IF(AB$f=`"対象外`",W$f,AB$f))"
    $ws.Range("Q${f}:Q$l").Formula = "=IF(Y$f=`"`",`"`",X$f)"
    $dup = { param($k) "COUNTIFS($($k)_集計日,Y$f,$($k)_番号,AA$f,$($k)_金額,AB$f,$($k)_内容,V$f&`"`")" }
    $ws.Range("R${f}:R$l").Formula = (Get-JudgeExpr @{
        Used = "Y$f"; Date = "Y$f"; Month = "Z$f"; Key = "U$f"; No = "AA$f"; Amount = "AB$f"; Noun = '名前'
        Limit = "IF($isExp,設定_経費上限,設定_売上上限)"
        Dup = "IFERROR(IF($isExp,$(& $dup '経費'),$(& $dup '売上'))+(COUNTIFS(`$Y`$${f}:`$Y`$$l,Y$f,`$AA`$${f}:`$AA`$$l,AA$f,`$AB`$${f}:`$AB`$$l,AB$f,`$V`$${f}:`$V`$$l,V$f&`"`")>1),0)>0"
        DupText = '重複・登録済みの可能性'
    })
    Set-Style $ws.Range("M${f}:R$l") @{ Bg = 'Calc'; Bottom = 'Line' }
    Set-Style $ws.Range("M${f}:M$l") @{ Fmt = $Fmt.Date; Align = 'C' }
    Set-Style $ws.Range("P${f}:P$l") @{ Fmt = $Fmt.YenIn; Align = 'R' }
    Set-Style $ws.Range("T${f}:AB$l") @{ Fg = 'Sub'; Size = 8 }
    foreach ($c in 'Y', 'Z') { $ws.Range("$c${f}:$c$l").NumberFormat = $Fmt.Date }
    Add-Rule $ws.Range("M${f}:R$l") "=LEFT(`$R$f,3)=`"エラー`"" @{ Bg = 'ErrBg'; Fg = 'ErrText' }
    Add-Rule $ws.Range("R${f}:R$l") "=LEFT(`$R$f,3)=`"要確認`"" @{ Bg = 'WarnBg'; Fg = 'WarnText' }

    Set-Freeze $ws "A$f"
    Set-Print $ws ("='{0}'!`$B`$2:INDEX('{0}'!`$R:`$R,{1}+{2})" -f $Sheets.Csv, ($f + 9), $last) $true 0 "`$${h}:`$$h"
    # このシートだけは保護しない。他のブックから貼り付けると「ロック」の書式も移り、
    # 保護していると次回から貼り付けできなくなるため
}
