# 設定シート

function Build-Config($wb, $options) {
    $ws = $wb.Worksheets.Item($Sheets.Config)
    Initialize-Sheet $ws @(2, 26, 22, 62, 24, 2)
    Add-Title $ws '設定' '最初に一度だけ設定します。クリーム色のセルを変更してください。' 'E'
    Add-Header $ws 'B5:E5' @('項目', '設定値', '説明', 'チェック')
    $rows = @(
        @(6, '屋号・会社名', $options.Company, 'ダッシュボードの右上に表示されます。', '=IF(LEN(C6)=0,"未設定（空欄で表示）","OK")'),
        @(7, '集計開始年度', $options.StartFY, 'この年度から 10 年度分を集計します。範囲外の日付は「エラー」になります。', '=IF(IFERROR(AND(ISNUMBER(C7),C7>=2000,C7<=2080,C7=INT(C7)),FALSE),"OK","エラー：2000〜2080の整数")'),
        @(8, '年度の開始月', $options.StartMonth, '個人事業主は 1、4 月〜翌 3 月の法人は 4 を選びます。', '=IF(IFERROR(AND(ISNUMBER(C8),C8>=1,C8<=12,C8=INT(C8)),FALSE),"OK","エラー：1〜12の整数")'),
        @(9, '金額の表示基準', '税込', '画面の表示だけに使います。入力する金額はどちらかに統一してください（税の自動計算はしません）。', '=IF(OR(C9="税込",C9="税抜"),"OK","エラー：税込か税抜")'),
        @(10, '売上の要確認金額', 1000000, 'この金額以上の売上を「要確認」にします。空欄なら確認しません。', '=IF(OR(LEN(C10)=0,ISNUMBER(C10)),"OK","エラー：数値で入力")'),
        @(11, '経費の要確認金額', 500000, 'この金額以上の経費を「要確認」にします。空欄なら確認しません。', '=IF(OR(LEN(C11)=0,ISNUMBER(C11)),"OK","エラー：数値で入力")')
    )
    foreach ($r in $rows) {
        Set-Cell $ws "B$($r[0])" $r[1] @{ Bold = $true; Indent = 1 }
        Set-Cell $ws "C$($r[0])" $r[2] @{ Bg = 'Input'; Align = 'C'; Unlock = $true }
        Set-Cell $ws "D$($r[0])" $r[3] @{ Fg = 'Sub'; Wrap = $true; Indent = 1 }
        Set-Cell $ws "E$($r[0])" $r[4] @{ Bg = 'Calc'; Indent = 1 }
    }
    Set-Style $ws.Range('B6:E11') @{ Bottom = 'Line'; Height = 32 }
    $ws.Range('C7').NumberFormat = '0'
    $ws.Range('C10:C11').NumberFormat = '#,##0'

    $v = $ws.Range('C7').Validation; $v.Add(1, 1, 1, '2000', '2080')
    $v.ErrorTitle = '集計開始年度'; $v.ErrorMessage = '2000〜2080 の整数を入力してください。'
    Add-List $ws.Range('C8') '1,2,3,4,5,6,7,8,9,10,11,12' '年度の開始月' '1〜12 から選んでください。'
    Add-List $ws.Range('C9') '税込,税抜' '表示基準' '税込か税抜を選んでください。'
    $v = $ws.Range('C10:C11').Validation; $v.Add(2, 1, 5, '0')
    $v.ErrorTitle = '要確認金額'; $v.ErrorMessage = '0 より大きい数値を入力するか、空欄にしてください。'
    Add-Rule $ws.Range('E6:E11') '=LEFT($E6,3)="エラー"' @{ Bg = 'ErrBg'; Fg = 'ErrText' }

    Set-Cell $ws 'B13' '集計対象期間' @{ Bold = $true; Indent = 1 }
    Set-Cell $ws 'C13' '=TEXT(設定_開始日,"yyyy/m/d")&"〜"&TEXT(設定_終了日,"yyyy/m/d")' @{ Bg = 'Calc'; Align = 'C' }
    Set-Cell $ws 'D13' '上の設定から自動計算されます。' @{ Fg = 'Sub'; Indent = 1 }
    $ws.Rows.Item(13).RowHeight = 28
    Set-Print $ws "='$($Sheets.Config)'!`$B`$2:`$E`$13" $true 1
    Protect-Sheet $ws
}
