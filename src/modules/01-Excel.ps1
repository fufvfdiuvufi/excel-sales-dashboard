# Excel の起動と終了。ビルドとテストの両方から使う

function Start-Excel {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
    $xl
}

function Set-VirtualPrinter($xl) {
    # 既定のプリンターがネットワーク機器だと印刷設定のたびに通信して遅くなるため、
    # この Excel の中だけ仮想プリンターに切り替える (Windows の既定のプリンターは変わらない)。
    # ブックを 1 つ以上開いてから呼ぶこと
    $pdf = 'Microsoft Print to PDF'
    $dev = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Devices' -ErrorAction SilentlyContinue).$pdf
    if ($dev) { try { $xl.ActivePrinter = "$pdf on $(($dev -split ',')[1])" } catch { Write-Warning "仮想プリンターに切り替えできません: $_" } }
}

function Stop-Excel($xl) {
    # 子オブジェクト (シート・グラフなど) の参照を先に解放してから終了する。
    # 逆の順にすると、終了処理中の Excel に解放要求が届いてクラッシュすることがある
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
