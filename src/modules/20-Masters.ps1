# 取引先マスタ・経費カテゴリマスタ

function Build-Master($wb, [string]$sheet, [string]$kind, [string]$noun, [string]$noteLabel, [int]$rows, [string]$list, [object[]]$items) {
    $ws = $wb.Worksheets.Item($sheet)
    $f = $Layout.MasterFirst; $l = $f + $rows - 1
    Initialize-Sheet $ws @(2, 16, 28, 44, 12, 18, 26, 2)
    Add-Title $ws $sheet "ここに登録した名前が、$($kind)入力のプルダウンに表示されます（最大 $rows 件）。" 'G'
    Set-Cell $ws 'B4' 'クリーム色のセルに入力します。名前を変更・削除すると、入力済みの行は「要確認（未登録）」になります。' @{ Fg = 'Sub'; Indent = 1 }
    Add-Header $ws "B$($f-1):G$($f-1)" @('No', $noun, $noteLabel, '件数', "累計$kind", 'チェック')

    $no = New-Object 'object[,]' $rows, 1
    for ($i = 0; $i -lt $rows; $i++) { $no[$i, 0] = $i + 1 }
    Set-Cell $ws "B${f}:B$l" $null @{ Align = 'C'; Fg = 'Sub'; Bg = 'Calc' }
    Set-Value $ws.Range("B${f}:B$l") $no
    Set-Style $ws.Range("C${f}:D$l") @{ Bg = 'Input'; Unlock = $true; Indent = 1 }
    for ($i = 0; $i -lt $items.Count; $i++) {
        Set-Value $ws.Range("C$($f+$i)") $items[$i][0]; Set-Value $ws.Range("D$($f+$i)") $items[$i][1]
    }
    Set-Cell $ws "E${f}:E$l" "=IF(LEN(INDEX(`$C:`$C,ROW()))=0,`"`",COUNTIF($($kind)_番号,`$B$f))" @{ Bg = 'Calc'; Fmt = '#,##0' }
    Set-Cell $ws "F${f}:F$l" "=IF(LEN(INDEX(`$C:`$C,ROW()))=0,`"`",SUMIFS($($kind)_金額,$($kind)_番号,`$B$f))" @{ Bg = 'Calc'; Fmt = $Fmt.Yen }
    Set-Cell $ws "G${f}:G$l" ("=IF(LEN(INDEX(`$C:`$C,ROW()))=0,IF(LEN(INDEX(`$D:`$D,ROW()))>0,`"エラー：名前が未入力`",`"`")," +
        "IF(TRIM(INDEX(`$C:`$C,ROW()))<>INDEX(`$C:`$C,ROW())&`"`",`"エラー：前後に空白`"," +
        "IF(SUMPRODUCT(--(範囲_$list=INDEX(`$C:`$C,ROW())))>1,`"エラー：名前が重複`",`"OK`")))") @{ Bg = 'Calc'; Indent = 1 }
    Set-Style $ws.Range("B${f}:G$l") @{ Bottom = 'Line' }
    Add-Rule $ws.Range("G${f}:G$l") "=LEFT(`$G$f,3)=`"エラー`"" @{ Bg = 'ErrBg'; Fg = 'ErrText' }

    # 同じ名前の二重登録を入力時に止める
    $ws.Activate(); [void]$ws.Range("C$f").Select()
    $v = $ws.Range("C${f}:C$l").Validation
    $v.Add(7, 1, 1, "=COUNTIF(`$C`$${f}:`$C`$$l,C$f)=1")
    $v.ErrorTitle = '重複'; $v.ErrorMessage = '同じ名前がすでに登録されています。'

    Set-Freeze $ws "A$f"
    Set-Print $ws ("='{0}'!`$B`$2:INDEX('{0}'!`$G:`$G,{1}+ROWS(一覧_{2}))" -f $sheet, ($f - 1), $list) $false 0 "`$$($f-1):`$$($f-1)"
    Protect-Sheet $ws
}

function Set-Freeze($ws, [string]$cell) {
    $ws.Activate()
    $w = $ws.Application.ActiveWindow
    $w.FreezePanes = $false; $w.ScrollRow = 1; $w.ScrollColumn = 1
    [void]$ws.Range($cell).Select()
    $w.FreezePanes = $true
}

function Build-Masters($wb, $options) {
    Build-Master $wb $Sheets.Clients '売上' '取引先名' '備考' $Layout.ClientRows '取引先' $options.Clients
    Build-Master $wb $Sheets.Cats '経費' 'カテゴリ名' '内容の例' $Layout.CatRows 'カテゴリ' $options.Cats
}
