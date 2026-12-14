# テスト共通部品: 判定、独立計算、Excel 操作。Run-Tests.ps1 から読み込む

$results = New-Object System.Collections.Generic.List[object]
$metrics = [ordered]@{}
$script:group = ''

function Test([string]$name, [scriptblock]$body) {
    # $body は失敗内容の文字列を返す。何も返さなければ合格
    try { $bad = @(& $body | Where-Object { $null -ne $_ }) }
    catch { $bad = @("例外: $($_.Exception.Message) ($($_.InvocationInfo.ScriptLineNumber) 行目)") }
    $detail = ($bad | Select-Object -First 3) -join ' / '
    $results.Add([pscustomobject]@{ Group = $script:group; Name = $name; Ok = ($bad.Count -eq 0); Detail = $detail })
    Write-Host ('[{0}] {1}{2}' -f $(if ($bad.Count) { 'NG' } else { 'OK' }), $name, $(if ($bad.Count) { " … $($bad.Count) 件: $detail" }))
}

function Same($label, $expected, $actual) {
    # 違うときだけ説明を返す。数値は浮動小数点の誤差を許容する
    if ($expected -is [string] -or $actual -is [string] -or $null -eq $actual) {
        if ("$expected" -cne "$actual") { "${label}: 期待 [$expected] / 実際 [$actual]" }
    }
    elseif ([math]::Abs([double]$expected - [double]$actual) -gt 0.000001) { "${label}: 期待 [$expected] / 実際 [$actual]" }
}

# --- CSV からの独立計算 (Excel の数式は使わない) ---

function Read-Sample([string]$name) {
    Import-Csv (Join-Path $root "samples\$name") -Encoding UTF8 | ForEach-Object {
        $p = @($_.PSObject.Properties.Value)
        [pscustomobject]@{ D = [datetime]::ParseExact($p[0], 'yyyy/MM/dd', $null); K = $p[1]; A = [double]$p[3] }
    }
}

function SumOf($rows, [datetime]$from, [datetime]$to, $key) {
    # $from 以上 $to 未満の合計
    $t = 0.0
    foreach ($r in $rows) { if ($r.D -ge $from -and $r.D -lt $to -and ($null -eq $key -or $r.K -eq $key)) { $t += $r.A } }
    $t
}

function CountOf([datetime]$from, [datetime]$to) {
    $n = 0
    foreach ($r in $S) { if ($r.D -ge $from -and $r.D -lt $to) { $n++ } }
    foreach ($r in $E) { if ($r.D -ge $from -and $r.D -lt $to) { $n++ } }
    $n
}

function Rate($now, $was, $hasNow, $hasWas) {
    if (-not $hasNow -or -not $hasWas -or $was -le 0) { '—' } else { $now / $was - 1 }
}

function Get-Expected([int]$fy, [int]$pos, [int]$start) {
    # カードに表示されるべき値。$pos = 0 は通年、1〜12 は年度内の月の位置
    $y0 = [datetime]::new($fy, $start, 1)
    $last = 0
    foreach ($i in 1..12) { if (CountOf $y0.AddMonths($i - 1) $y0.AddMonths($i)) { $last = $i } }
    if ($pos) { $from = $y0.AddMonths($pos - 1); $to = $from.AddMonths(1); $cmpTo = $to }
    else { $from = $y0; $to = $y0.AddMonths(12); $cmpTo = $y0.AddMonths([math]::Max($last, 1)) }
    $sets = @{
        Now = @($from, $to)
        M1  = @($cmpTo.AddMonths(-1), $cmpTo);  M0 = @($cmpTo.AddMonths(-2), $cmpTo.AddMonths(-1))
        Y1  = @($from, $cmpTo);                 Y0 = @($from.AddYears(-1), $cmpTo.AddYears(-1))
    }
    $v = @{}
    foreach ($k in $sets.Keys) {
        $a, $b = $sets[$k]; $s1 = SumOf $S $a $b; $e1 = SumOf $E $a $b
        $v[$k] = @{ N = (CountOf $a $b); V = @($s1, $e1, ($s1 - $e1)); R = $(if ($s1 -gt 0) { ($s1 - $e1) / $s1 } else { '—' }) }
    }
    $diff = { param($x, $y) if ($x.R -is [string] -or $y.R -is [string]) { '—' } else { ($x.R - $y.R) * 100 } }
    @{
        Values = @($v.Now.V) + $v.Now.R
        Mom = @(0..2 | ForEach-Object { Rate $v.M1.V[$_] $v.M0.V[$_] $v.M1.N $v.M0.N }) + (& $diff $v.M1 $v.M0)
        Yoy = @(0..2 | ForEach-Object { Rate $v.Y1.V[$_] $v.Y0.V[$_] $v.Y1.N $v.Y0.N }) + (& $diff $v.Y1 $v.Y0)
    }
}

# --- Excel 操作 ---

function Open-Copy([string]$file) {
    $p = Join-Path $work ([guid]::NewGuid().ToString('N') + '.xlsx')
    Copy-Item (Join-Path $Dist $file) $p
    $xl.Workbooks.Open($p, 0)
}

function Sheet($wb, [string]$key) { $wb.Worksheets.Item($Sheets[$key]) }
function Put($ws, [string]$addr, $value) { Set-Value $ws.Range($addr) $value }

function Write-Rows($ws, $rows) {
    # 入力シートの先頭行から書き込む。$null のセルは空欄のまま残す
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $c = 0
        foreach ($v in $rows[$i]) { if ($null -ne $v) { Put $ws "$('BCDEF'[$c])$(9 + $i)" $v }; $c++ }
    }
}

function Find-Errors($wb) {
    # 全シートの数式から、エラー値になっているものを探す
    foreach ($ws in $wb.Worksheets) {
        $cells = $null
        try { $ws.Unprotect(); $cells = $ws.UsedRange.SpecialCells(-4123, 16) } catch { $cells = $null }   # 該当なしは例外になる
        if ($cells) { "$($ws.Name)!$($cells.Address($false, $false))" }
    }
}

function Paste-Csv($wb, [string]$name) {
    # 利用者と同じく、CSV を Excel で開き、貼り付け欄へ通常の貼り付けをする
    $c = $xl.Workbooks.Open((Join-Path $root "samples\$name"))
    [void]$c.Worksheets.Item(1).UsedRange.Copy((Sheet $wb Csv).Range('B16'))
    $c.Close($false)
}

function Read-Zip([string]$path) {
    $h = @{}
    $z = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        foreach ($e in $z.Entries) {
            $h[$e.FullName] = ''
            if ($e.Name -match '\.(xml|rels|vml)$') { $r = New-Object IO.StreamReader($e.Open()); $h[$e.FullName] = $r.ReadToEnd(); $r.Dispose() }
        }
    }
    finally { $z.Dispose() }
    $h
}

# --- 照合 ---

function Test-Cards($wb, [int]$start, [int[]]$years, [int[]]$positions) {
    $d = Sheet $wb Dashboard
    $cards = @(@('売上', 'B', 'D'), @('経費', 'F', 'H'), @('利益', 'J', 'L'), @('利益率', 'N', 'P'))
    foreach ($fy in $years) {
        foreach ($pos in $positions) {
            $label = $(if ($pos) { "$((($start + $pos - 2) % 12) + 1)月" } else { '通年' })
            Put $d 'C5' $fy; Put $d 'G5' $label
            $x = Get-Expected $fy $pos $start
            for ($i = 0; $i -lt 4; $i++) {
                $n, $a, $z = $cards[$i]
                Same "$fy $label $n" $x.Values[$i] $d.Range("${a}9").Value2
                Same "$fy $label ${n}の前月比" $x.Mom[$i] $d.Range("${z}10").Value2
                Same "$fy $label ${n}の前年比" $x.Yoy[$i] $d.Range("${z}11").Value2
            }
        }
    }
}

function Test-Reports($wb, [int]$start, [int]$fy) {
    # 月別・取引先別・カテゴリ別集計を独立計算と照合する
    $d = Sheet $wb Dashboard; Put $d 'C5' $fy; Put $d 'G5' '通年'
    $y0 = [datetime]::new($fy, $start, 1)
    $m = Sheet $wb Monthly
    foreach ($i in 0..11) {
        $a = $y0.AddMonths($i); $b = $a.AddMonths(1); $r = 7 + $i; $t = $a.ToString('yyyy-MM')
        $sv = SumOf $S $a $b; $ev = SumOf $E $a $b
        Same "$t 年月" $a.ToOADate() $m.Range("B$r").Value2
        Same "$t 売上" $sv $m.Range("C$r").Value2; Same "$t 経費" $ev $m.Range("F$r").Value2; Same "$t 利益" ($sv - $ev) $m.Range("I$r").Value2
    }
    Same "$fy 年度売上" (SumOf $S $y0 $y0.AddYears(1)) $m.Range('C19').Value2
    foreach ($p in @(@('ByClient', $S), @('ByCat', $E))) {
        $ws = Sheet $wb $p[0]; $table = $ws.Range('B7:P40').Value2    # 列: 1 順位, 2 名前, 3-14 月, 15 合計
        $total = 0; $prev = [double]::MaxValue; $found = @()
        for ($q = 1; $q -le 34; $q++) {
            $name = "$($table[$q, 2])"; if (-not $name) { continue }
            $found += $name
            foreach ($i in 0..11) { $a = $y0.AddMonths($i); Same "$name $($a.ToString('yyyy-MM'))" (SumOf $p[1] $a $a.AddMonths(1) $name) $table[$q, (3 + $i)] }
            $v = [double]$table[$q, 15]; $total += $v
            if ($v -gt $prev) { "$($p[0]): 並びが降順でない ($name)" }
            $prev = $v
        }
        $p[1] | Where-Object { $_.D -ge $y0 -and $_.D -lt $y0.AddYears(1) } | ForEach-Object K | Sort-Object -Unique | Where-Object { $_ -notin $found } | ForEach-Object { "$_ の行がない" }
        Same "$($p[0]) 合計" (SumOf $p[1] $y0 $y0.AddYears(1)) $ws.Range('P6').Value2
        Same "$($p[0]) 各行の和" $total $ws.Range('P6').Value2
    }
}

# --- 結果の書き出し ---

function Write-Report([string]$path) {
    $ng = @($results | Where-Object { -not $_.Ok })
    $md = New-Object System.Collections.Generic.List[string]
    $md.AddRange([string[]]@(
        '# テスト結果', '', '`tests/Run-Tests.ps1` が実機の Excel を操作して書き出した結果です（手で編集していません）。', '',
        "- 実行日: $(Get-Date -Format 'yyyy-MM-dd')",
        "- 環境: $((Get-CimInstance Win32_OperatingSystem).Caption)、Excel $($metrics['Excel'])、PowerShell $($PSVersionTable.PSVersion)",
        "- **合計 $($results.Count) 項目: 合格 $($results.Count - $ng.Count)、不合格 $($ng.Count)**", '',
        '期待値は、Excel の数式を使わず、CSV から PowerShell で独立に計算しています。', '',
        '## 性能の実測', '', '| 項目 | 値 |', '|---|---|'))
    foreach ($k in $metrics.Keys) { if ($k -like '上限*') { $md.Add("| $k | $($metrics[$k]) |") } }
    foreach ($g in $results | Group-Object Group) {
        $md.AddRange([string[]]@('', "## $($g.Name)", '', '| 結果 | 項目 | 備考 |', '|---|---|---|'))
        foreach ($t in $g.Group) { $md.Add("| $(if ($t.Ok) { '合格' } else { '**不合格**' }) | $($t.Name -replace '\|', '\|') | $($t.Detail -replace '\|', '\|') |") }
    }
    $md.Add(''); $md.Add((Get-Content (Join-Path $PSScriptRoot '未検証項目.md') -Encoding UTF8 -Raw).Trim())
    [IO.File]::WriteAllText($path, ($md -join "`n") + "`n", (New-Object Text.UTF8Encoding $false))
    Write-Host "`n合計 $($results.Count) 項目: 合格 $($results.Count - $ng.Count) / 不合格 $($ng.Count)"
}
