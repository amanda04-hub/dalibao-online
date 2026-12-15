@echo off
set "CONV_SELF=%~f0"
set "CONV_ARG=%~1"
powershell -NoProfile -STA -ExecutionPolicy Bypass -Command "$s=[IO.File]::ReadAllText($env:CONV_SELF,[Text.Encoding]::UTF8); $i=$s.IndexOf('#'+'#PS'); . ([ScriptBlock]::Create($s.Substring($i)))"
exit /b
##PS
# 大禮包線上版：把舊案資料夾裡的 .doc、.xls（還有 .odt、.ods）一次轉成 .docx、.xlsx。
# 用法：雙擊後選資料夾，或把資料夾拖到這個檔案上。
# 原資料夾不動，另外做一份「資料夾名（新格式）」放在旁邊。只在這台電腦處理，不連網、不上傳。
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$owner = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true }
function Show-Msg($text, $icon = 'Information') {
    if ($env:CONV_QUIET) { Write-Host "[訊息] $text"; return }   # 測試用
    [System.Windows.Forms.MessageBox]::Show($owner, $text, '轉新格式', 'OK', $icon) | Out-Null
}

$map = @{ '.doc' = '.docx'; '.odt' = '.docx'; '.xls' = '.xlsx'; '.ods' = '.xlsx' }

# 1. 選資料夾
$src = $env:CONV_ARG
if (-not $src -or -not (Test-Path -LiteralPath $src -PathType Container)) {
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = '請選舊案資料夾（裡面的 .doc、.xls 會轉成 .docx、.xlsx）'
    if ($dlg.ShowDialog($owner) -ne 'OK') { exit }
    $src = $dlg.SelectedPath
}
$src = (Resolve-Path -LiteralPath $src).ProviderPath.TrimEnd('\')

$olds = @(Get-ChildItem -LiteralPath $src -Recurse -File | Where-Object { $map.ContainsKey($_.Extension.ToLower()) -and -not $_.Name.StartsWith('~$') })
if ($olds.Count -eq 0) {
    Show-Msg "這個資料夾裡沒有 .doc、.xls 舊格式，不用轉。`n直接把資料夾拖進網頁就可以。"
    exit
}

# 2. 找轉檔的程式：先用 Word／Excel，沒有就用 LibreOffice
function Test-Com($name) { try { $o = New-Object -ComObject $name; $o.Quit() | Out-Null; [Runtime.InteropServices.Marshal]::ReleaseComObject($o) | Out-Null; $true } catch { $false } }
$hasWord = Test-Com 'Word.Application'
$hasExcel = Test-Com 'Excel.Application'
$soffice = @("$env:ProgramFiles\LibreOffice\program\soffice.exe", "${env:ProgramFiles(x86)}\LibreOffice\program\soffice.exe") | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
if (-not $hasWord -and -not $hasExcel -and -not $soffice) {
    Show-Msg "這台電腦找不到 Word、Excel 或 LibreOffice，沒辦法轉。`n請換一台有裝 Word 的電腦再試。" 'Warning'
    exit
}

# 3. 複製一份到「資料夾名（新格式）」
$parent = [IO.Path]::GetDirectoryName($src)
$leaf = [IO.Path]::GetFileName($src)
if (-not $parent) { $parent = [Environment]::GetFolderPath('Desktop'); $leaf = $src.TrimEnd(':', '\') }
$dst = Join-Path $parent "$leaf（新格式）"
$n = 2
while (Test-Path -LiteralPath $dst) { $dst = Join-Path $parent "$leaf（新格式$n）"; $n++ }
Write-Host "複製資料夾到：$dst"
Copy-Item -LiteralPath $src -Destination $dst -Recurse

$files = @(Get-ChildItem -LiteralPath $dst -Recurse -File | Where-Object { $map.ContainsKey($_.Extension.ToLower()) -and -not $_.Name.StartsWith('~$') })
$word = $null; $excel = $null
$ok = 0; $bad = @()

function Get-Target($f) {
    $base = [IO.Path]::Combine($f.DirectoryName, [IO.Path]::GetFileNameWithoutExtension($f.Name))
    $ext = $map[$f.Extension.ToLower()]
    $t = "$base$ext"; $k = 2
    while (Test-Path -LiteralPath $t) { $t = "$base（$k）$ext"; $k++ }
    $t
}

function Convert-Office($f, $out) {
    $isWord = $map[$f.Extension.ToLower()] -eq '.docx'
    if ($isWord -and $hasWord) {
        if (-not $script:word) {
            $script:word = New-Object -ComObject Word.Application
            $script:word.Visible = $false; $script:word.DisplayAlerts = 0
            try { $script:word.AutomationSecurity = 3 } catch {}
        }
        # 唯讀開、不問轉換、密碼故意給錯（有密碼的檔會開不了，跳過）
        $d = $script:word.Documents.Open($f.FullName, $false, $true, $false, 'x')
        try { try { $d.SaveAs2($out, 16) } catch { $d.SaveAs([ref]$out, [ref]16) } } finally { $d.Close(0) }
        return
    }
    if (-not $isWord -and $hasExcel) {
        if (-not $script:excel) {
            $script:excel = New-Object -ComObject Excel.Application
            $script:excel.Visible = $false; $script:excel.DisplayAlerts = $false
            try { $script:excel.AskToUpdateLinks = $false; $script:excel.EnableEvents = $false; $script:excel.AutomationSecurity = 3 } catch {}
        }
        $b = $script:excel.Workbooks.Open($f.FullName, 0, $true, [Type]::Missing, 'x')
        try { $b.SaveAs($out, 51) } finally { $b.Close($false) }
        return
    }
    if (-not $soffice) { throw '沒有可以轉這種檔的程式' }
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('conv' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    try {
        $fmt = $map[$f.Extension.ToLower()].TrimStart('.')
        Start-Process -FilePath $soffice -ArgumentList @('--headless', '--convert-to', $fmt, '--outdir', "`"$tmp`"", "`"$($f.FullName)`"") -Wait -NoNewWindow
        $made = Get-ChildItem -LiteralPath $tmp -File | Select-Object -First 1
        if (-not $made) { throw 'LibreOffice 沒有轉出來' }
        Move-Item -LiteralPath $made.FullName -Destination $out
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
}

# 4. 一份一份轉，轉好的把舊檔刪掉（刪的是複製出來那份，原資料夾不動）
try {
    $i = 0
    foreach ($f in $files) {
        $i++
        $rel = $f.FullName
        $cut = $rel.IndexOf([IO.Path]::GetFileName($dst) + '\')
        if ($cut -ge 0) { $rel = $rel.Substring($cut + [IO.Path]::GetFileName($dst).Length + 1) }
        Write-Host "（$i/$($files.Count)）$rel"
        $out = Get-Target $f
        try {
            Convert-Office $f $out
            if (-not (Test-Path -LiteralPath $out)) { throw '沒有轉出來' }
            Remove-Item -LiteralPath $f.FullName -Force
            $ok++
        } catch {
            if (Test-Path -LiteralPath $out) { Remove-Item -LiteralPath $out -Force -ErrorAction SilentlyContinue }
            $bad += $rel
        }
    }
} finally {
    foreach ($app in @($word, $excel)) {
        if ($app) { try { $app.Quit() | Out-Null } catch {}; [Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null }
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# 5. 告訴使用者結果，打開新資料夾
$msg = "轉好了 $ok 份。`n`n新資料夾：`n$dst`n`n原本的資料夾沒有動。請把新資料夾拖進網頁。"
if ($bad.Count) {
    $msg += "`n`n下面 $($bad.Count) 份轉不了（可能有密碼或檔案壞了），原樣留在新資料夾裡，要自己用 Word／Excel 另存：`n" + (($bad | Select-Object -First 15) -join "`n")
    if ($bad.Count -gt 15) { $msg += "`n……還有 $($bad.Count - 15) 份" }
}
Show-Msg $msg
if (-not $env:CONV_QUIET) { Start-Process explorer.exe -ArgumentList "/select,`"$dst`"" }
