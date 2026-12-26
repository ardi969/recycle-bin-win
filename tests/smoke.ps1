# Smoke tests for recycle-bin-win.ps1 - builds fixture $I/$R pairs byte
# by byte and runs the script as a subprocess. Works on Linux pwsh and
# Windows alike:
#   pwsh -File tests/smoke.ps1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:Pass = 0
$script:Fail = 0
function Assert {
    param([string]$Name, [bool]$Condition)
    if ($Condition) {
        $script:Pass++
        Write-Output "ok   - $Name"
    } else {
        $script:Fail++
        Write-Output "FAIL - $Name"
    }
}

$root = Split-Path -Parent $PSScriptRoot
$scriptPath = Join-Path $root 'recycle-bin-win.ps1'
$pwsh = (Get-Process -Id $PID).Path
$tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("recycle-bin-smoke-" + [guid]::NewGuid().ToString('N'))
$sidFolder = Join-Path $tmp 'bin/S-1-5-21-111-222-333-1001'
New-Item -ItemType Directory -Path $sidFolder -Force | Out-Null

function Invoke-Tool {
    param([string[]]$ToolArgs)
    $out = & $pwsh -NoProfile -File $scriptPath @ToolArgs 2>&1
    return @{ Output = (@($out) -join "`n"); ExitCode = $LASTEXITCODE }
}

function New-InfoFile {
    param([string]$Path, [long]$Version, [long]$Size, [string]$DeletedUtc, [string]$Original)
    $deleted = [System.DateTime]::Parse($DeletedUtc,
        [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AssumeUniversal -bor
        [System.Globalization.DateTimeStyles]::AdjustToUniversal)
    $ms = New-Object System.IO.MemoryStream
    $bw = New-Object System.IO.BinaryWriter($ms)
    $bw.Write($Version)
    $bw.Write($Size)
    $bw.Write($deleted.ToFileTimeUtc())
    if ($Version -eq 2) {
        $bw.Write([int]($Original.Length + 1))
        $bw.Write([System.Text.Encoding]::Unicode.GetBytes($Original + [char]0))
    } else {
        $field = New-Object byte[] 520
        $pathBytes = [System.Text.Encoding]::Unicode.GetBytes($Original)
        [System.Array]::Copy($pathBytes, $field, $pathBytes.Length)
        $bw.Write($field)
    }
    $bw.Flush()
    [System.IO.File]::WriteAllBytes($Path, $ms.ToArray())
    $bw.Dispose(); $ms.Dispose()
}

try {
    # 1. v2 file, data present (100 bytes on disk, header says 204800)
    New-InfoFile (Join-Path $sidFolder '$IABC123.docx') 2 204800 '2026-12-20T10:00:00Z' 'C:\Users\hamdan\Documents\report.docx'
    [System.IO.File]::WriteAllBytes((Join-Path $sidFolder '$RABC123.docx'), (New-Object byte[] 100))
    # 2. v1 folder on D:, data is a directory with one file
    New-InfoFile (Join-Path $sidFolder '$IDEF456') 1 5242880 '2026-11-01T08:00:00Z' 'D:\photos\old-trip'
    $tripDir = Join-Path $sidFolder '$RDEF456'
    New-Item -ItemType Directory -Path $tripDir | Out-Null
    [System.IO.File]::WriteAllBytes((Join-Path $tripDir 'img1.jpg'), (New-Object byte[] 3000))
    # 3. v2, data missing, big
    New-InfoFile (Join-Path $sidFolder '$IGHI789.iso') 2 2147483648 '2026-12-25T09:36:00Z' 'C:\temp\big.iso'
    # 4. orphan data, no metadata
    [System.IO.File]::WriteAllBytes((Join-Path $sidFolder '$RJKL012.bin'), (New-Object byte[] 5000))
    # 5. invalid metadata (too short), data present
    [System.IO.File]::WriteAllBytes((Join-Path $sidFolder '$IMNO345'), (New-Object byte[] 10))
    [System.IO.File]::WriteAllBytes((Join-Path $sidFolder '$RMNO345'), (New-Object byte[] 10))
    # 6. v2 small and old
    New-InfoFile (Join-Path $sidFolder '$IPQR678.exe') 2 1024 '2026-06-01T00:00:00Z' 'C:\Users\hamdan\Downloads\setup.exe'
    [System.IO.File]::WriteAllBytes((Join-Path $sidFolder '$RPQR678.exe'), (New-Object byte[] 1024))

    $binRoot = Join-Path $tmp 'bin'
    $now = '2026-12-26T09:36:00Z'

    # --- main scan via parent $Recycle.Bin-style folder, JSON ---
    $r = Invoke-Tool @('-Path', $binRoot, '-Now', $now, '-AsJson')
    Assert 'items found -> exit 0' ($r.ExitCode -eq 0)
    $doc = $r.Output | ConvertFrom-Json
    Assert 'JSON items is an array of 6' (@($doc.items).Count -eq 6)
    Assert 'summary items 6 / shown 6' ($doc.summary.items -eq 6 -and $doc.summary.shown -eq 6)
    $expectedTotal = 204800 + 5242880 + 2147483648 + 5000 + 0 + 1024
    Assert 'summary total size' ($doc.summary.total_size_bytes -eq $expectedTotal)
    Assert 'summary orphan/invalid/data-missing = 1/1/1' (
        $doc.summary.orphans -eq 1 -and $doc.summary.invalid -eq 1 -and $doc.summary.data_missing -eq 1)
    $driveC = @($doc.summary.drives | Where-Object { $_.drive -eq 'C' })[0]
    $driveD = @($doc.summary.drives | Where-Object { $_.drive -eq 'D' })[0]
    Assert 'per-drive summary C=3 D=1' ($driveC.items -eq 3 -and $driveD.items -eq 1)

    $byName = @{}
    foreach ($i in $doc.items) { if ($i.name) { $byName[$i.name] = $i } }
    Assert 'v2 parsed: report.docx path/size/age' (
        $byName['report.docx'].original_path -eq 'C:\Users\hamdan\Documents\report.docx' -and
        $byName['report.docx'].size_bytes -eq 204800 -and
        $byName['report.docx'].age_days -eq 6.0 -and
        $byName['report.docx'].data_size_bytes -eq 100 -and
        $byName['report.docx'].is_folder -eq $false)
    Assert 'v1 parsed: old-trip folder on D' (
        $byName['old-trip'].drive -eq 'D' -and $byName['old-trip'].is_folder -eq $true -and
        $byName['old-trip'].data_size_bytes -eq 3000)
    Assert 'data-missing flagged, age 1.0' (
        (@($byName['big.iso'].flags) -contains 'DATA-MISSING') -and
        $byName['big.iso'].data_present -eq $false -and $byName['big.iso'].age_days -eq 1.0)
    $orphan = @($doc.items | Where-Object { @($_.flags) -contains 'ORPHAN' })[0]
    Assert 'orphan: no path, size from disk' ($null -eq $orphan.original_path -and $orphan.size_bytes -eq 5000)
    Assert 'newest first by default' ($doc.items[0].name -eq 'big.iso')
    Assert 'undated items sink to the end' ($null -eq $doc.items[5].deleted_at)

    # --- filters ---
    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-Drive', 'C', '-AsJson')
    $doc = $r.Output | ConvertFrom-Json
    Assert 'drive filter C -> 3 items' ($r.ExitCode -eq 0 -and @($doc.items).Count -eq 3)

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-Name', '*setup*', '-AsJson')
    $doc = $r.Output | ConvertFrom-Json
    Assert 'name filter -> setup.exe only, summary still whole bin' (
        @($doc.items).Count -eq 1 -and $doc.items[0].name -eq 'setup.exe' -and $doc.summary.items -eq 6)

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-OlderThanDays', '30', '-AsJson')
    $doc = $r.Output | ConvertFrom-Json
    Assert 'older-than 30d -> old-trip + setup' (@($doc.items).Count -eq 2)

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-MinSize', '1M', '-Sort', 'Size', '-AsJson')
    $doc = $r.Output | ConvertFrom-Json
    Assert 'min-size 1M sort size -> big.iso, old-trip' (
        @($doc.items).Count -eq 2 -and $doc.items[0].name -eq 'big.iso' -and $doc.items[1].name -eq 'old-trip')

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-Top', '2', '-AsJson')
    $doc = $r.Output | ConvertFrom-Json
    Assert 'top 2' (@($doc.items).Count -eq 2 -and $doc.summary.shown -eq 2)

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-Name', '*nope*')
    Assert 'no match -> exit 1' ($r.ExitCode -eq 1 -and $r.Output -match 'No items match')

    # --- table / quiet / csv / detail ---
    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now)
    Assert 'table shows paths, flags, total' (
        $r.ExitCode -eq 0 -and $r.Output -match 'report\.docx' -and
        $r.Output -match 'DATA-MISSING' -and $r.Output -match 'Total: 6 item')

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-Quiet')
    Assert 'quiet one-liner' ($r.ExitCode -eq 0 -and $r.Output -match '^6 item\(s\), .* total$')

    $csv = Join-Path $tmp 'out.csv'
    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-ExportCsv', $csv)
    $csvRows = @(Import-Csv -LiteralPath $csv)
    Assert 'csv has 6 rows' ($r.ExitCode -eq 0 -and $csvRows.Count -eq 6)

    $r = Invoke-Tool @('-Path', $sidFolder, '-Now', $now, '-Detail')
    Assert 'detail shows info/data names + sid' (
        $r.Output -match '\$IABC123\.docx' -and $r.Output -match 'S-1-5-21-111')

    # --- empty bin ---
    $emptyBin = Join-Path $tmp 'empty-bin'
    New-Item -ItemType Directory -Path $emptyBin | Out-Null
    $r = Invoke-Tool @('-Path', $emptyBin, '-AsJson')
    $doc = $r.Output | ConvertFrom-Json
    Assert 'empty bin -> exit 1, JSON items []' ($r.ExitCode -eq 1 -and @($doc.items).Count -eq 0)
    $r = Invoke-Tool @('-Path', $emptyBin)
    Assert 'empty bin table -> exit 1' ($r.ExitCode -eq 1 -and $r.Output -match 'empty')

    # --- emptying (on a copy) ---
    $copyBin = Join-Path $tmp 'copy-bin'
    Copy-Item -LiteralPath $sidFolder -Destination $copyBin -Recurse
    $r = Invoke-Tool @('-Path', $copyBin, '-Empty', '-WhatIf')
    Assert 'empty -WhatIf -> exit 0, files remain' (
        $r.ExitCode -eq 0 -and $r.Output -match 'What if' -and
        (Test-Path -LiteralPath (Join-Path $copyBin '$IABC123.docx')))
    $r = Invoke-Tool @('-Path', $copyBin, '-Empty', '-Force')
    Assert 'empty -Force -> exit 0, pairs deleted' (
        $r.ExitCode -eq 0 -and
        @(Get-ChildItem -LiteralPath $copyBin -Force).Count -eq 0)
    $r = Invoke-Tool @('-Path', $copyBin, '-Empty', '-Force')
    Assert 'empty again -> exit 1 nothing to empty' ($r.ExitCode -eq 1)

    # --- usage errors ---
    $r = Invoke-Tool @('-Path', (Join-Path $tmp 'does-not-exist'))
    Assert 'missing folder -> exit 2' ($r.ExitCode -eq 2)
    $r = Invoke-Tool @('-Path', $sidFolder, '-Empty', '-Name', '*x*')
    Assert 'empty + filter -> exit 2' ($r.ExitCode -eq 2)
    $r = Invoke-Tool @('-Path', $sidFolder, '-MinSize', 'banana')
    Assert 'bad min-size -> exit 2' ($r.ExitCode -eq 2)
    $r = Invoke-Tool @('-Path', $sidFolder, '-Drive', 'CD')
    Assert 'bad drive -> exit 2' ($r.ExitCode -eq 2)
    if ($env:OS -ne 'Windows_NT') {
        $r = Invoke-Tool @()
        Assert 'live scan off Windows -> exit 2' ($r.ExitCode -eq 2 -and $r.Output -match 'needs Windows')
    }
    $r = Invoke-Tool @('-Help')
    Assert 'help -> exit 0' ($r.ExitCode -eq 0 -and $r.Output -match 'recycle-bin-win')
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Output ''
Write-Output "$script:Pass passed, $script:Fail failed"
if ($script:Fail -gt 0) { exit 1 }
exit 0
