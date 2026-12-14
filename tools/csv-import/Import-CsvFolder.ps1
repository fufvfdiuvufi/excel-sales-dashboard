<#
.SYNOPSIS
  「取込」フォルダーの CSV を、売上・経費集計ツールの入力シートへ自動で追加する（任意機能）。
.DESCRIPTION
  ファイル名が「売上」「sales」で始まる CSV は売上入力へ、「経費」「expense」で始まる CSV は経費入力へ追加する。
  - 実行前に必ずブックのバックアップを作る
  - 登録済みの行 (日付・名前・内容・金額が同じ) は追加しない
  - 日付や金額を読み取れない行は追加せず、画面に表示する
  - CSV の文字はすべて文字列として書き込み、「=」などで始まる値を数式として実行させない
.PARAMETER Workbook
  対象のブック。省略すると、このスクリプトと同じフォルダーにある xlsx を使う。
.PARAMETER Folder
  CSV を置くフォルダー。省略すると、このスクリプトと同じ場所の「取込」フォルダー。
.PARAMETER DryRun
  ブックを変更せず、追加される件数だけを表示する。
#>
[CmdletBinding()]
param([string]$Workbook, [string]$Folder = (Join-Path $PSScriptRoot '取込'), [switch]$DryRun)

$ErrorActionPreference = 'Stop'
$FirstRow = 9; $MaxRows = 5000    # src/modules/00-Common.ps1 の $Layout と合わせる

$Columns = @{
    Date   = '日付', '年月日', '取引日', '売上日', '支払日', '計上日', '発生日', '請求日', '利用日'
    売上   = '取引先', '取引先名', '顧客名', '顧客', '得意先', '得意先名', '請求先', '会社名'
    経費   = 'カテゴリ', 'カテゴリ名', '経費カテゴリ', '勘定科目', '科目', '費目', '分類'
    Text   = '内容', '案件・内容', '支払先・内容', '摘要', '件名', '案件名', '品目', '商品名', '詳細'
    Amount = '金額', '金額（円）', '税込金額', '合計金額', '請求金額', '売上金額', '支払金額', '合計'
    Note   = '備考', 'メモ', 'コメント'
}

function Read-CsvText([string]$path) {
    # UTF-8 として正しければ UTF-8、そうでなければ Shift_JIS とみなす
    $bytes = [IO.File]::ReadAllBytes($path)
    try { $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch { $text = [Text.Encoding]::GetEncoding(932).GetString($bytes) }
    $text.TrimStart([char]0xFEFF)
}

function ConvertTo-DateValue([string]$s) {
    $s = $s.Normalize([Text.NormalizationForm]::FormKC).Trim()
    $d = [datetime]::MinValue
    [string[]]$formats = 'yyyy/M/d', 'yyyy-M-d', 'yyyy.M.d', 'yyyyMMdd', 'yyyy年M月d日', 'yyyy/M/d H:mm', 'yyyy/M/d H:mm:ss', 'yyyy-M-d H:mm:ss'
    if ([datetime]::TryParseExact($s, $formats, [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$d)) { $d.Date }
}

function ConvertTo-AmountValue([string]$s) {
    $s = $s.Normalize([Text.NormalizationForm]::FormKC).Trim() -replace '[¥\\円,\s]', '' -replace '^[△▲]', '-'
    $n = [decimal]0
    if ($s -and [decimal]::TryParse($s, 'AllowLeadingSign, AllowDecimalPoint', [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { $n }
}

function Get-RowKey($date, [string]$name, [string]$text, $amount) {
    '{0:yyyyMMdd}|{1}|{2}|{3:0.####}' -f $date, $name.Trim(), $text.Trim(), [decimal]$amount
}

function Read-Rows([string]$path, [string]$kind) {
    $rows = @(Read-CsvText $path | ConvertFrom-Csv)
    if (-not $rows) { return }
    $headers = @($rows[0].PSObject.Properties.Name)
    $map = @{}
    foreach ($k in 'Date', $kind, 'Text', 'Amount', 'Note') { $map[$k] = $headers | Where-Object { $Columns[$k] -contains $_.Trim() } | Select-Object -First 1 }
    $lack = @('Date', $kind, 'Amount' | Where-Object { -not $map[$_] })
    if ($lack) { throw "見出しを判定できません（$($headers -join ', ')）。日付・$(if ($kind -eq '売上') { '取引先' } else { 'カテゴリ' })・金額の列が必要です。" }
    $line = 1
    foreach ($r in $rows) {
        $line++
        $get = { param($k) if ($map[$k]) { "$($r.($map[$k]))".Trim() } else { '' } }
        $date = ConvertTo-DateValue (& $get 'Date'); $amount = ConvertTo-AmountValue (& $get 'Amount')
        [pscustomobject]@{
            Line = $line; Date = $date; Name = & $get $kind; Text = & $get 'Text'; Amount = $amount; Note = & $get 'Note'
            Problem = $(if (-not $date) { "日付を読み取れません「$(& $get 'Date')」" } elseif ($null -eq $amount) { "金額を読み取れません「$(& $get 'Amount')」" })
        }
    }
}

# --- 対象の確認 ---
if (-not $Workbook) {
    $found = @(Get-ChildItem $PSScriptRoot -Filter *.xlsx | Where-Object { $_.Name -notlike '~$*' -and $_.Name -notlike '*_backup_*' })
    if ($found.Count -ne 1) { throw "対象のブックを 1 つに決められません（$($found.Count) 個見つかりました）。このスクリプトと同じフォルダーに、ブックを 1 つだけ置いてください。" }
    $Workbook = $found[0].FullName
}
$Workbook = (Resolve-Path -LiteralPath $Workbook).ProviderPath
try { $h = [IO.File]::Open($Workbook, 'Open', 'ReadWrite', 'None'); $h.Close() }
catch { throw 'ブックが開かれているか、書き込みできません。Excel を閉じてから、もう一度実行してください。' }

New-Item -ItemType Directory -Force $Folder | Out-Null
$jobs = @(foreach ($f in Get-ChildItem -LiteralPath $Folder -Filter *.csv) {
    $kind = switch -Regex ($f.Name) { '^(売上|sales)' { '売上' } '^(経費|expense)' { '経費' } }
    if (-not $kind) { Write-Warning "$($f.Name): ファイル名を「売上」か「経費」で始めてください。スキップします。"; continue }
    try { [pscustomobject]@{ File = $f; Kind = $kind; Rows = @(Read-Rows $f.FullName $kind); Added = 0 } }
    catch { Write-Warning "$($f.Name): $($_.Exception.Message) スキップします。" }
})
if (-not $jobs) { Write-Host "取り込む CSV がありません: $Folder"; return }

# --- 取り込み ---
$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3    # マクロ無効
    $wb = $xl.Workbooks.Open($Workbook, 0)
    $changed = $false
    foreach ($job in $jobs) {
        $ws = $wb.Worksheets.Item("$($job.Kind)入力")
        $old = $ws.Range("B${FirstRow}:F$($FirstRow + $MaxRows - 1)").Value2
        $have = @{}; $last = 0
        for ($i = 1; $i -le $MaxRows; $i++) {
            $used = $false
            for ($c = 1; $c -le 5; $c++) { if ("$($old[$i, $c])" -ne '') { $used = $true; break } }
            if (-not $used) { continue }
            $last = $i
            $oldDate = $old[$i, 1]; $oldAmount = $old[$i, 4]
            if ($oldDate -is [double] -and $oldAmount -is [double]) {
                $k = Get-RowKey ([datetime]::FromOADate($oldDate)) "$($old[$i, 2])" "$($old[$i, 3])" $oldAmount
                $have[$k] = 1 + $have[$k]
            }
        }
        $new = New-Object System.Collections.Generic.List[object]; $dup = 0
        foreach ($r in $job.Rows) {
            if ($r.Problem) { Write-Warning "$($job.File.Name) $($r.Line) 行目: $($r.Problem) 追加しません。"; continue }
            $k = Get-RowKey $r.Date $r.Name $r.Text $r.Amount
            if ($have[$k] -gt 0) { $have[$k]--; $dup++; continue }
            $new.Add($r)
        }
        if ($last + $new.Count -gt $MaxRows) { throw "$($job.Kind)入力の空き行が足りません（追加 $($new.Count) 行、残り $($MaxRows - $last) 行）。ブックは変更していません。" }
        if ($new.Count -and -not $DryRun) {
            $data = New-Object 'object[,]' $new.Count, 5
            for ($i = 0; $i -lt $new.Count; $i++) {
                $data[$i, 0] = [double]$new[$i].Date.ToOADate(); $data[$i, 3] = [double]$new[$i].Amount
                # 先頭の ' により、Excel は必ず文字列として扱う (数式・日付への変換を防ぐ)
                $data[$i, 1] = "'" + $new[$i].Name; $data[$i, 2] = "'" + $new[$i].Text
                if ($new[$i].Note) { $data[$i, 4] = "'" + $new[$i].Note }
            }
            $top = $FirstRow + $last
            $ws.Range("B${top}:F$($top + $new.Count - 1)").Value2 = $data
            $changed = $true
        }
        $job.Added = $new.Count
        Write-Host ("{0}: {1}入力へ {2} 行{3}（登録済み {4} 行、読み取り不可 {5} 行）" -f $job.File.Name, $job.Kind, $new.Count, $(if ($DryRun) { '追加予定' } else { '追加' }), $dup, @($job.Rows | Where-Object Problem).Count)
    }
    if ($changed) {
        $backup = Join-Path (Split-Path $Workbook) ('{0}_backup_{1:yyyyMMdd_HHmmss}.xlsx' -f [IO.Path]::GetFileNameWithoutExtension($Workbook), (Get-Date))
        Copy-Item -LiteralPath $Workbook $backup
        $wb.Save()
        Write-Host "バックアップ: $(Split-Path $backup -Leaf)"
    }
    $wb.Close($false)
}
finally {
    $ws = $null; $wb = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}

if (-not $DryRun) {
    # 処理した CSV は「取込済み」へ移す
    $done = Join-Path $Folder '取込済み'; New-Item -ItemType Directory -Force $done | Out-Null
    foreach ($job in $jobs) { Move-Item -LiteralPath $job.File.FullName (Join-Path $done ('{0:yyyyMMdd_HHmmss}_{1}' -f (Get-Date), $job.File.Name)) }
}
