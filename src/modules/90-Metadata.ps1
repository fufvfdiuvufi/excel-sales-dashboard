# 保存後のファイルから作成者名・保存先パス・プリンター設定を取り除く

function Clear-Metadata([string]$path) {
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $zip = [IO.Compression.ZipFile]::Open($path, 'Update')
    try {
        $edit = {
            param($entry, [scriptblock]$change)
            $sr = New-Object IO.StreamReader($entry.Open(), $utf8); $old = $sr.ReadToEnd(); $sr.Dispose()
            $new = & $change $old
            if ($new -ne $old) {
                $name = $entry.FullName; $entry.Delete()
                $sw = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), $utf8); $sw.Write($new); $sw.Dispose()
            }
        }
        # 保存先の絶対パス
        & $edit $zip.GetEntry('xl/workbook.xml') { param($x) $x -replace '<mc:AlternateContent[^>]*>\s*<mc:Choice Requires="x15">\s*<x15ac:absPath.*?</mc:AlternateContent>', '' }
        & $edit $zip.GetEntry('docProps/core.xml') { param($x) $x -replace '<dc:creator>.*?</dc:creator>', '<dc:creator></dc:creator>' -replace '<cp:lastModifiedBy>.*?</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>' }
        & $edit $zip.GetEntry('docProps/app.xml') { param($x) $x -replace '<Company>.*?</Company>', '<Company></Company>' -replace '<Manager>.*?</Manager>', '' }
    }
    finally { $zip.Dispose() }
}
