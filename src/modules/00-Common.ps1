# 共通部品: レイアウト定数、配色、書式ヘルパー、名前定義
# セル位置・行数の上限・色を変更するときは、このファイルだけを直す。

$Sheets = [ordered]@{
    Dashboard = 'ダッシュボード'
    Sales     = '売上入力'
    Expense   = '経費入力'
    Csv       = 'CSV取込'
    Monthly   = '月別集計'
    Yearly    = '年間集計'
    ByClient  = '取引先別集計'
    ByCat     = 'カテゴリ別集計'
    Clients   = '取引先マスタ'
    Cats      = '経費カテゴリマスタ'
    Config    = '設定'
    Manual    = '操作マニュアル'
    Calc      = '計算'
}

$Layout = @{
    InputFirst = 9;  InputRows = 5000     # 売上入力・経費入力
    MasterFirst = 7; ClientRows = 100; CatRows = 30
    Years = 10                            # 集計できる年度数
    CsvHeader = 16;  CsvRows = 1000; CsvCols = 10
    CalcFirst = 3                         # 計算シートの各表の開始行
}
$Layout.InputLast  = $Layout.InputFirst + $Layout.InputRows - 1
$Layout.ClientLast = $Layout.MasterFirst + $Layout.ClientRows - 1
$Layout.CatLast    = $Layout.MasterFirst + $Layout.CatRows - 1
$Layout.CsvFirst   = $Layout.CsvHeader + 1
$Layout.CsvLast    = $Layout.CsvHeader + $Layout.CsvRows
$Layout.Months     = $Layout.Years * 12

$Theme = @{
    Navy = '1B2F57'; Blue = '2563C9'; Sky = '1497B8'; Pale = 'B9C9E3'
    Input = 'FFF8E1'; InputLine = 'E8D9A8'; Calc = 'EEF3FA'; Card = 'F3F7FD'; Line = 'D5DEEB'
    Text = '1F2937'; Sub = '5B6B82'; White = 'FFFFFF'
    ErrBg = 'FBDCDC'; ErrText = 'A31515'; WarnBg = 'FDEBC8'; WarnText = '8A5200'; OkText = '1D6B45'
}
$FontName = 'Meiryo UI'
# Excel の表示形式は、色名だけ表示言語に合わせる必要がある (ファイルには [Red] で保存される)
$Red = $(if ((Get-Culture).Name -like "ja*") { "[赤]" } else { "[Red]" })
$Fmt = @{
    Yen = "#,##0;$Red-#,##0;0"; YenDash = "#,##0;$Red-#,##0;`"-`""; YenCard = "`"¥`"#,##0;$Red`"¥`"-#,##0;`"¥`"0"; YenIn = "#,##0;$Red-#,##0"
    Diff = '+#,##0;-#,##0;0'; Pct = '0.0%'; Change = '+0.0%;-0.0%;±0.0%'; Point = '+0.0"pt";-0.0"pt";±0.0"pt"'
    Date = 'yyyy/mm/dd'; Month = 'yyyy"年"m"月"'; FY = '0"年度"'
}
$Missing = [Type]::Missing

function ConvertTo-XlColor([string]$hex) {
    $r = [Convert]::ToInt32($hex.Substring(0, 2), 16); $g = [Convert]::ToInt32($hex.Substring(2, 2), 16); $b = [Convert]::ToInt32($hex.Substring(4, 2), 16)
    $r + 256 * $g + 65536 * $b
}
function Get-C([string]$name) { ConvertTo-XlColor $Theme[$name] }

function Set-Value($r, $value) { Set-Prop $r "Value2" $value }
function Set-Prop($target, [string]$prop, $value) {
    # PowerShell 5.1 は COM プロパティへの代入で最初の型を使い回し、別の型 (数値・配列) で失敗することがある。
    # IDispatch を直接呼んで回避する
    if ($value -is [int] -or $value -is [long]) { $value = [double]$value }
    $argv = New-Object 'object[]' 1; $argv[0] = $value.PSObject.BaseObject
    [void][System.__ComObject].InvokeMember($prop, [Reflection.BindingFlags]::SetProperty, $null, $target, $argv)
}

function Set-Cell($ws, [string]$addr, $value, [hashtable]$style = @{}) {
    # 値または数式を設定する。"=" で始まる文字列は数式として扱う
    $r = $ws.Range($addr)
    if ($null -ne $value) {
        if ($value -is [string] -and $value.StartsWith("=")) { $r.Formula = $value } else { Set-Value $r $value }
    }
    Set-Style $r $style
}

function Set-Style($r, [hashtable]$s) {
    if ($s.Bg)     { $r.Interior.Color = Get-C $s.Bg }
    if ($s.Fg)     { $r.Font.Color = Get-C $s.Fg }
    if ($s.Size)   { $r.Font.Size = $s.Size }
    if ($s.Bold)   { $r.Font.Bold = $true }
    if ($s.Fmt)    { $r.NumberFormat = $s.Fmt }
    if ($s.Wrap)   { $r.WrapText = $true }
    if ($s.Indent) { $r.IndentLevel = $s.Indent }
    if ($s.Height) { $r.RowHeight = [int]$s.Height }
    switch ($s.Align) { 'L' { $r.HorizontalAlignment = -4131 } 'C' { $r.HorizontalAlignment = -4108 } 'R' { $r.HorizontalAlignment = -4152 } }
    if ($s.Unlock) { $r.Locked = $false }
    if ($s.Bottom) { $b = $r.Borders.Item(9); $b.LineStyle = 1; $b.Color = Get-C $s.Bottom
                     if ($r.Rows.Count -gt 1) { $b = $r.Borders.Item(12); $b.LineStyle = 1; $b.Color = Get-C $s.Bottom } }
    if ($s.Merge)  { $r.Merge() }
}

function Initialize-Sheet($ws, [double[]]$widths) {
    $ws.Cells.Font.Name = $FontName
    $ws.Cells.Font.Size = 10
    $ws.Cells.Font.Color = Get-C 'Text'
    $ws.Cells.VerticalAlignment = -4108
    for ($i = 0; $i -lt $widths.Count; $i++) { $ws.Columns.Item($i + 1).ColumnWidth = $widths[$i] }
    $ws.Activate()
    $ws.Application.ActiveWindow.DisplayGridlines = $false
    $ws.Application.ActiveWindow.Zoom = 100
}

function Add-Title($ws, [string]$title, [string]$lead, [string]$lastCol) {
    $ws.Rows.Item(1).RowHeight = 8
    Set-Cell $ws "B2:${lastCol}2" $null @{ Bg = 'Navy'; Fg = 'White'; Height = 34 }
    Set-Cell $ws 'B2' $title @{ Size = 16; Bold = $true; Indent = 1 }
    $ws.Rows.Item(3).RowHeight = 22
    Add-Link $ws 'B3' $Sheets.Dashboard 'A1' '← ダッシュボード'
    Set-Cell $ws 'C3' $lead @{ Fg = 'Sub'; Indent = 1 }
}

function Add-Link($ws, [string]$addr, [string]$sheet, [string]$target, [string]$text) {
    [void]$ws.Hyperlinks.Add($ws.Range($addr), '', "'$sheet'!$target", "$sheet へ移動", $text)
    $r = $ws.Range($addr); $r.Font.Name = $FontName; $r.Font.Size = 9; $r.Font.Color = Get-C 'Blue'; $r.Font.Underline = -4142
}

function Add-Header($ws, [string]$range, [string[]]$labels) {
    $r = $ws.Range($range)
    for ($i = 0; $i -lt $labels.Count; $i++) { Set-Value $r.Cells.Item(1, $i + 1) $labels[$i] }
    Set-Style $r @{ Bg = 'Navy'; Fg = 'White'; Bold = $true; Align = 'C'; Height = 24; Wrap = $true }
}

function Add-List($r, [string]$source, [string]$title, [string]$message, [int]$alert = 1) {
    $v = $r.Validation; $v.Delete()
    $v.Add(3, $alert, 1, $source)
    $v.IgnoreBlank = $true; $v.InCellDropdown = $true
    $v.ErrorTitle = $title; $v.ErrorMessage = $message
}

function Add-Rule($r, [string]$formula, [hashtable]$s) {
    # 条件付き書式 (数式)。数式はアクティブセル基準なので、先に範囲の左上を選択する
    $r.Worksheet.Activate(); [void]$r.Cells.Item(1, 1).Select()
    $f = $r.FormatConditions.Add(2, 0, $formula)
    if ($s.Bg) { $f.Interior.Color = Get-C $s.Bg }
    if ($s.Fg) { $f.Font.Color = Get-C $s.Fg }
    if ($s.Bottom) { $b = $f.Borders.Item(4); $b.LineStyle = 1; $b.Color = Get-C $s.Bottom }
    $f.StopIfTrue = $false
}

function Set-Print($ws, [string]$area, [bool]$landscape, [int]$tall, [string]$titleRows) {
    # $tall = 0 なら縦方向のページ数は自動
    $p = $ws.PageSetup
    if ($p.PaperSize -ne 9) { $p.PaperSize = 9 }    # A4
    $p.Orientation = $(if ($landscape) { 2 } else { 1 })
    $p.Zoom = $false; $p.FitToPagesWide = 1; Set-Prop $p "FitToPagesTall" $(if ($tall) { $tall } else { $false })
    $p.LeftMargin = 28; $p.RightMargin = 28; $p.TopMargin = 34; $p.BottomMargin = 40; $p.FooterMargin = 18
    $p.CenterHorizontally = $true
    $p.LeftFooter = '&8&A'; $p.RightFooter = '&8&P / &N'
    if ($titleRows) { $p.PrintTitleRows = $titleRows }
    # 印刷範囲。INDEX を含む場合はデータ行数に合わせて自動で伸縮する
    [void]$ws.Names.Add('Print_Area', $area)
}

function Protect-Sheet($ws) {
    # 誤操作の防止が目的のため、パスワードは設定しない
    $ws.Protect($Missing, $true, $true, $true, $false, $false, $true, $true, $false, $false, $false, $false, $false, $false, $true, $false)
    $ws.EnableSelection = 0
}

function Register-Names($wb) {
    $L = $Layout; $calc = $Sheets.Calc
    $def = [ordered]@{
        '設定_開始年度' = "='$calc'!`$B`$3"; '設定_開始月' = "='$calc'!`$B`$4"
        '設定_開始日' = "='$calc'!`$B`$5";   '設定_終了日' = "='$calc'!`$B`$6"
        '設定_売上上限' = "='$calc'!`$B`$7"; '設定_経費上限' = "='$calc'!`$B`$8"
        '選択_年度' = "='$calc'!`$B`$10";    '選択_月位置' = "='$calc'!`$B`$11"
        '選択_年度先頭' = "='$calc'!`$B`$12"; '選択_最終位置' = "='$calc'!`$B`$13"
        '一覧_年度' = "='$calc'!`$D`$3:`$D`$12"; '一覧_月' = "='$calc'!`$T`$3:`$T`$15"
        '範囲_取引先' = "='$($Sheets.Clients)'!`$C`$$($L.MasterFirst):`$C`$$($L.ClientLast)"
        '範囲_カテゴリ' = "='$($Sheets.Cats)'!`$C`$$($L.MasterFirst):`$C`$$($L.CatLast)"
    }
    foreach ($p in @(@('売上', $Sheets.Sales), @('経費', $Sheets.Expense))) {
        foreach ($c in @(@('内容', 'D'), @('判定', 'G'), @('集計日', 'H'), @('年月', 'I'), @('番号', 'J'), @('金額', 'K'))) {
            $def["$($p[0])_$($c[0])"] = "='{0}'!`${1}`${2}:`${1}`${3}" -f $p[1], $c[1], $L.InputFirst, $L.InputLast
        }
    }
    # プルダウン用: 最後に入力された行までの可変範囲 (途中に空行があっても欠けない)
    $def['一覧_取引先'] = "='{0}'!`$C`${1}:INDEX('{0}'!`$C`${1}:`$C`${2},MAX(1,SUMPRODUCT(MAX((範囲_取引先<>`"`")*(ROW(範囲_取引先)-{3})))))" -f $Sheets.Clients, $L.MasterFirst, $L.ClientLast, ($L.MasterFirst - 1)
    $def['一覧_カテゴリ'] = "='{0}'!`$C`${1}:INDEX('{0}'!`$C`${1}:`$C`${2},MAX(1,SUMPRODUCT(MAX((範囲_カテゴリ<>`"`")*(ROW(範囲_カテゴリ)-{3})))))" -f $Sheets.Cats, $L.MasterFirst, $L.CatLast, ($L.MasterFirst - 1)
    foreach ($k in $def.Keys) { [void]$wb.Names.Add($k, $def[$k]) }
}
