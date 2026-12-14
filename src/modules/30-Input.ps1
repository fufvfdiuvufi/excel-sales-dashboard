# 売上入力・経費入力シート (列構成は共通)
#   入力: B 日付 / C 取引先・カテゴリ / D 内容 / E 金額 / F 備考
#   自動: G 判定 / H 集計日 / I 年月 (月初日) / J マスタ番号 / K 集計金額

# 値のゆらぎを吸収する数式部品。CSV取込シートでも同じものを使う
function Get-DateExpr([string]$x) {
    # 日付 → シリアル値。8 桁数値・文字列・全角にも対応し、解釈できなければ 0
    $ymd = { param($v) "DATEVALUE(TEXT($v,`"0000`"`"/`"`"00`"`"/`"`"00`"))" }
    "IFERROR(IF(ISNUMBER($x),IF(AND($x>=19000101,$x<=21001231),$(& $ymd $x),INT($x)),IFERROR(DATEVALUE(ASC(TRIM($x))),$(& $ymd "VALUE(ASC(TRIM($x)))"))),0)"
}
function Get-AmountExpr([string]$x) {
    # 金額 → 数値。"¥12,000" "１２０００" "△500" "500円" にも対応し、解釈できなければ "対象外"
    $t = "ASC(TRIM($x))"
    foreach ($p in @(@('¥', ''), @('￥', ''), @('\', ''), @('円', ''), @('△', '-'), @('▲', '-'))) { $t = "SUBSTITUTE($t,`"$($p[0])`",`"$($p[1])`")" }
    "IFERROR(IF(ISNUMBER($x),$x,IF(LEN(TRIM($x))=0,`"対象外`",NUMBERVALUE($t,`".`",`",`"))),`"対象外`")"
}
function Get-MasterExpr([string]$x, [string]$range) {
    # 名前 → マスタ番号。未登録は 0
    "IFERROR(MATCH($x&`"`",$range,0),IFERROR(MATCH(TRIM($x),$range,0),0))"
}
function Get-JudgeExpr($a) {
    # 判定文。$a: Used, Date, Month, Key, No, Amount, Dup の各式と Noun, Limit, DupText
    "=IF($($a.Used)=`"`",`"`",IF($($a.Date)=0,`"エラー：日付を確認`",IF($($a.Month)=0,`"エラー：日付が集計期間外`"," +
    "IF($($a.Amount)=`"対象外`",`"エラー：金額を確認`"," +
    "IF($($a.No)=0,IF(IFERROR(LEN(TRIM($($a.Key))),1)=0,`"要確認：$($a.Noun)が未入力`",`"要確認：$($a.Noun)が未登録`")," +
    "IF($($a.Amount)=0,`"要確認：金額が0円`",IF($($a.Amount)<0,`"要確認：マイナス金額`"," +
    "IF($($a.Amount)<>INT($($a.Amount)),`"要確認：金額に小数`",IF($($a.Amount)>=$($a.Limit),`"要確認：金額が大きい`"," +
    "IF($($a.Dup),`"要確認：$($a.DupText)`",`"OK`"))))))))))"
}

function Build-InputSheet($wb, [string]$sheet, [string]$kind, [string]$dateLabel, [string]$noun, [string]$textLabel, [string]$limitName, $csvPath) {
    $ws = $wb.Worksheets.Item($sheet)
    $f = $Layout.InputFirst; $l = $Layout.InputLast
    Initialize-Sheet $ws @(2, 16, 24, 40, 15, 22, 28, 12, 11, 8, 14, 2)
    Add-Title $ws $sheet "クリーム色のセルだけ入力します。CSV はコピーして「値の貼り付け」で取り込めます（最大 $('{0:N0}' -f $Layout.InputRows) 行）。" 'K'

    # 件数サマリー
    $i = 0
    foreach ($h in '入力件数', "集計した$($kind)合計", '入力位置', 'エラー（集計対象外）', '要確認（集計対象）') {
        $c = 'BCDEF'[$i++]
        Set-Cell $ws "${c}5" $h @{ Fg = 'Sub'; Size = 9; Align = 'C'; Bg = 'Card' }
    }
    $last = "IFERROR(MATCH(9.99E+307,$($kind)_集計日),0)"
    Set-Cell $ws 'B6' "=COUNT($($kind)_集計日)" @{ Fmt = '#,##0"件"' }
    Set-Cell $ws 'C6' "=SUM($($kind)_金額)" @{ Fmt = $Fmt.YenCard }
    Set-Cell $ws 'D6' "=IF($last>=$($Layout.InputRows),`"上限に達しました（マニュアル参照）`",HYPERLINK(`"#'$sheet'!B`"&($f+$last),`"次の入力行（`"&($f+$last)&`"行目）へ移動 →`"))"
    Set-Cell $ws 'E6' "=COUNTIF($($kind)_判定,`"エラー*`")" @{ Fmt = '#,##0"件"' }
    Set-Cell $ws 'F6' "=COUNTIF($($kind)_判定,`"要確認*`")" @{ Fmt = '#,##0"件"' }
    Set-Style $ws.Range('B6:F6') @{ Bold = $true; Size = 12; Align = 'C'; Bg = 'Card'; Height = 26 }
    Set-Style $ws.Range('D6') @{ Size = 10; Fg = 'Blue' }
    Add-Rule $ws.Range('E6') '=$E$6>0' @{ Bg = 'ErrBg'; Fg = 'ErrText' }
    Add-Rule $ws.Range('F6') '=$F$6>0' @{ Bg = 'WarnBg'; Fg = 'WarnText' }

    Set-Cell $ws 'B7:F7' $null @{ Bg = 'Input'; Align = 'C'; Size = 9; Fg = 'Sub' }; Set-Value $ws.Range('D7') '入力する列'
    Set-Cell $ws 'G7:K7' $null @{ Bg = 'Calc'; Align = 'C'; Size = 9; Fg = 'Sub' }; Set-Value $ws.Range('H7') '自動計算（編集不可）'
    Add-Header $ws 'B8:K8' @($dateLabel, $noun, $textLabel, '金額（円）', '備考', '判定', '集計日', '年月', '番号', '集計金額')

    # 入力欄
    Set-Style $ws.Range("B${f}:F$l") @{ Bg = 'Input'; Unlock = $true }
    Set-Style $ws.Range("B${f}:B$l") @{ Fmt = $Fmt.Date; Align = 'C' }
    Set-Style $ws.Range("E${f}:E$l") @{ Fmt = $Fmt.YenIn }
    $v = $ws.Range("B${f}:B$l").Validation
    $v.Add(4, 1, 1, '=設定_開始日', '=設定_終了日')
    $v.ErrorTitle = $dateLabel; $v.ErrorMessage = '集計対象期間内の日付を 2026/4/1 の形で入力してください。期間は「設定」シートで確認できます。'
    Add-List $ws.Range("C${f}:C$l") "=一覧_$(if ($kind -eq '売上') { '取引先' } else { 'カテゴリ' })" $noun "一覧から選んでください。新しい$($noun)は、先にマスタへ登録します。"
    $v = $ws.Range("E${f}:E$l").Validation
    $v.Add(1, 1, 1, '-9999999999', '9999999999')
    $v.ErrorTitle = '金額'; $v.ErrorMessage = '金額を整数で入力してください（返品・値引きはマイナス）。'

    # 補助列。INDEX(列,ROW()) で参照し、入力欄の切り取り・貼り付けで数式が壊れないようにする
    $at = { param($c) "INDEX(`$${c}:`$${c},ROW())" }
    $b = & $at 'B'; $c = & $at 'C'; $d = & $at 'D'; $e = & $at 'E'; $g = & $at 'F'
    $master = $(if ($kind -eq '売上') { '範囲_取引先' } else { '範囲_カテゴリ' })
    Set-Cell $ws "H${f}:H$l" "=IF(IFERROR(LEN($b&$c&$d&$e&$g),1)=0,`"`",$(Get-DateExpr $b))"
    Set-Cell $ws "I${f}:I$l" "=IF(H$f=`"`",`"`",IF(AND(H$f>=設定_開始日,H$f<=設定_終了日),H$f-DAY(H$f)+1,0))"
    Set-Cell $ws "J${f}:J$l" "=IF(H$f=`"`",`"`",$(Get-MasterExpr $c $master))"
    Set-Cell $ws "K${f}:K$l" "=IF(H$f=`"`",`"`",IF(I$f=0,`"対象外`",$(Get-AmountExpr $e)))"
    Set-Cell $ws "G${f}:G$l" (Get-JudgeExpr @{
        Used = "H$f"; Date = "H$f"; Month = "I$f"; Key = $c; No = "J$f"; Amount = "K$f"; Noun = $noun; Limit = $limitName
        Dup = "IFERROR(COUNTIFS($($kind)_集計日,H$f,$($kind)_番号,J$f,$($kind)_金額,K$f,$($kind)_内容,$d&`"`"),0)>1"; DupText = '重複の可能性'
    })
    Set-Style $ws.Range("G${f}:K$l") @{ Bg = 'Calc'; Fg = 'Sub'; Size = 9 }
    Set-Style $ws.Range("G${f}:G$l") @{ Indent = 1 }
    Set-Style $ws.Range("H${f}:H$l") @{ Fmt = 'yyyy/mm/dd;;"-"'; Align = 'C' }
    Set-Style $ws.Range("I${f}:I$l") @{ Fmt = 'yyyy/mm;;"-"'; Align = 'C' }
    Set-Style $ws.Range("J${f}:J$l") @{ Align = 'C' }
    Set-Style $ws.Range("K${f}:K$l") @{ Fmt = $Fmt.Yen; Align = 'R' }
    Set-Style $ws.Range("B${f}:K$l") @{ Bottom = 'Line' }
    Add-Rule $ws.Range("B${f}:G$l") "=LEFT(`$G$f,3)=`"エラー`"" @{ Bg = 'ErrBg'; Fg = 'ErrText' }
    Add-Rule $ws.Range("G${f}:G$l") "=LEFT(`$G$f,3)=`"要確認`"" @{ Bg = 'WarnBg'; Fg = 'WarnText' }

    if ($csvPath) { Write-InputRows $ws (Import-Csv $csvPath -Encoding UTF8) }

    [void]$ws.Range("B8:K$l").AutoFilter()
    Set-Freeze $ws "A$f"
    Set-Print $ws ("='{0}'!`$B`$2:INDEX('{0}'!`$G:`$G,MAX({1},{2}+{3}))" -f $sheet, ($f + 9), ($f - 1), $last) $false 0 '$8:$8'
    Protect-Sheet $ws
}

function Write-InputRows($ws, $rows) {
    $rows = @($rows); $data = New-Object 'object[,]' $rows.Count, 5
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $p = @($rows[$i].PSObject.Properties.Value)
        $data[$i, 0] = [double]([datetime]::ParseExact($p[0], 'yyyy/MM/dd', $null).ToOADate())
        $data[$i, 1] = $p[1]; $data[$i, 2] = $p[2]; $data[$i, 3] = [double]$p[3]
        if ($p[4]) { $data[$i, 4] = $p[4] }
    }
    $f = $Layout.InputFirst
    Set-Value $ws.Range("B${f}:F$($f + $rows.Count - 1)") $data
}

function Build-Inputs($wb, $options) {
    Build-InputSheet $wb $Sheets.Sales '売上' '売上日' '取引先' '案件・内容' '設定_売上上限' $options.SalesCsv
    Build-InputSheet $wb $Sheets.Expense '経費' '支払日' 'カテゴリ' '支払先・内容' '設定_経費上限' $options.ExpenseCsv
}
