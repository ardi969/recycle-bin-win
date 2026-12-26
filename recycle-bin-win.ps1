<#
.SYNOPSIS
    List (and optionally empty) the Windows Recycle Bin from the CLI.

.DESCRIPTION
    Reads the Recycle Bin storage directly: every deleted item is a pair
    of files in <Drive>:\$Recycle.Bin\<SID>\ - a $Ixxxxxx metadata file
    (original path, original size, deletion time) and a $Rxxxxxx data
    file/folder with the actual content. This script parses the $I files
    (both format v1, Vista-8, and v2, Windows 10/11) itself, so it can
    also inspect a copied/exported bin folder via -Path.

    Report shows deleted items newest first, a per-drive summary
    (item count + total size), and flags problems:
      DATA-MISSING  $I metadata exists but the $R data is gone
      ORPHAN        $R data exists but its $I metadata is gone
                    (original path unknown, size measured on disk)
      INVALID       $I file too short / unknown format version

    Default scan is the current user's bin on every fixed drive.
    -AllUsers scans every SID folder (needs admin for other users).
    -Empty empties per drive after confirmation (-Force skips the
    prompt, -WhatIf only shows what would happen). With -Path, -Empty
    deletes the $I/$R pairs in that folder instead of calling
    Clear-RecycleBin. Display filters cannot be combined with -Empty:
    emptying always means everything in scope.

    Exit codes: 0 = items found / emptying done (or -WhatIf)
                1 = bin empty, or nothing matched the filters,
                    or nothing to empty
                2 = usage error / scan or deletion failure /
                    live scan attempted off Windows

.EXAMPLE
    .\recycle-bin-win.ps1
    List the current user's Recycle Bin on all fixed drives.

.EXAMPLE
    .\recycle-bin-win.ps1 -Drive C -OlderThanDays 30 -Sort Size
    Only drive C:, deleted more than 30 days ago, biggest first.

.EXAMPLE
    .\recycle-bin-win.ps1 -Empty -Drive D
    Empty drive D:'s bin after a confirmation prompt.

.EXAMPLE
    .\recycle-bin-win.ps1 -Path D:\copied-bin\S-1-5-21-... -AsJson
    Inspect a copied bin folder (works anywhere PowerShell runs).
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [string[]]$Path,
    [string[]]$Drive,
    [switch]$AllUsers,
    [string]$Name,
    [double]$OlderThanDays = -1,
    [string]$MinSize,
    [ValidateSet('Deleted', 'Size', 'Name')]
    [string]$Sort = 'Deleted',
    [switch]$Ascending,
    [int]$Top = 0,
    [switch]$Detail,
    [switch]$Full,
    [switch]$Empty,
    [switch]$Force,
    [switch]$AsJson,
    [string]$ExportCsv,
    [switch]$Quiet,
    [string]$Now,
    [switch]$Help
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:Version = '1.0.0'

function Show-Usage {
    @"
recycle-bin-win $script:Version - list / empty the Windows Recycle Bin

Usage:
  recycle-bin-win.ps1 [-Drive C,D] [-AllUsers] [-Name WILDCARD]
                      [-OlderThanDays N] [-MinSize 10M]
                      [-Sort Deleted|Size|Name] [-Ascending] [-Top N]
                      [-Detail] [-Full] [-AsJson] [-ExportCsv FILE]
                      [-Quiet]
  recycle-bin-win.ps1 -Empty [-Drive C,D] [-Force] [-WhatIf]
  recycle-bin-win.ps1 -Path FOLDER [-Empty] [...]   (inspect a copied bin)

Exit codes: 0 items found / emptied, 1 empty or no match, 2 error.
"@
}

function Format-Size {
    param([long]$Bytes)
    if ($Bytes -lt 1024) { return "$Bytes B" }
    $units = @('KiB', 'MiB', 'GiB', 'TiB')
    $value = [double]$Bytes
    foreach ($u in $units) {
        $value /= 1024
        if ($value -lt 1024 -or $u -eq 'TiB') {
            return ('{0:0.0} {1}' -f $value, $u)
        }
    }
}

function ConvertTo-Bytes {
    param([string]$Text)
    if ($Text -match '^\s*(\d+(?:\.\d+)?)\s*([KMGT])?B?\s*$') {
        $mult = 1.0
        switch ($Matches[2]) {
            'K' { $mult = 1024 }
            'M' { $mult = 1024 * 1024 }
            'G' { $mult = 1024 * 1024 * 1024 }
            'T' { $mult = 1024.0 * 1024 * 1024 * 1024 }
        }
        return [long]([double]$Matches[1] * $mult)
    }
    return $null
}

function Get-DataSize {
    # Actual bytes of a $R entry on disk (recursive for folders).
    param([string]$LiteralPath)
    $item = Get-Item -LiteralPath $LiteralPath -Force -ErrorAction SilentlyContinue
    if ($null -eq $item) { return $null }
    if (-not $item.PSIsContainer) { return [long]$item.Length }
    $sum = 0L
    foreach ($f in @(Get-ChildItem -LiteralPath $LiteralPath -Recurse -File -Force -ErrorAction SilentlyContinue)) {
        $sum += $f.Length
    }
    return $sum
}

function Read-InfoFile {
    # Parse one $I metadata file. Returns $null when invalid.
    param([string]$LiteralPath)
    $bytes = [System.IO.File]::ReadAllBytes($LiteralPath)
    if ($bytes.Length -lt 24) { return $null }
    $version = [System.BitConverter]::ToInt64($bytes, 0)
    $size = [System.BitConverter]::ToInt64($bytes, 8)
    $fileTime = [System.BitConverter]::ToInt64($bytes, 16)
    if ($version -ne 1 -and $version -ne 2) { return $null }
    if ($size -lt 0) { return $null }
    try {
        $deletedUtc = [System.DateTime]::FromFileTimeUtc($fileTime)
    } catch { return $null }

    if ($version -eq 2) {
        if ($bytes.Length -lt 28) { return $null }
        $pathChars = [System.BitConverter]::ToInt32($bytes, 24)
        if ($pathChars -le 0) { return $null }
        $pathBytes = [Math]::Min($pathChars * 2, $bytes.Length - 28)
        $raw = [System.Text.Encoding]::Unicode.GetString($bytes, 28, $pathBytes)
    } else {
        # v1: fixed 520-byte (260 UTF-16 chars) path field at offset 24.
        $pathBytes = [Math]::Min(520, $bytes.Length - 24)
        $raw = [System.Text.Encoding]::Unicode.GetString($bytes, 24, $pathBytes)
    }
    $nul = $raw.IndexOf([char]0)
    if ($nul -ge 0) { $raw = $raw.Substring(0, $nul) }
    if ([string]::IsNullOrWhiteSpace($raw)) { return $null }

    return @{
        Version    = $version
        SizeBytes  = [long]$size
        DeletedUtc = $deletedUtc
        Original   = $raw
    }
}

function Get-BinItems {
    # All items in one bin folder (a SID folder, or any folder holding
    # $I/$R pairs). $DriveHint is the drive letter of the bin itself,
    # used when the original path carries no drive letter.
    param([string]$Folder, [string]$DriveHint, [datetime]$NowUtc)

    $entries = @(Get-ChildItem -LiteralPath $Folder -Force -ErrorAction SilentlyContinue)
    $dataBySuffix = @{}
    $infoEntries = @()
    foreach ($e in $entries) {
        if ($e.Name -match '^\$R(.+)$') { $dataBySuffix[$Matches[1]] = $e }
        elseif ($e.Name -match '^\$I(.+)$') { $infoEntries += $e }
    }

    $sid = ''
    $leaf = Split-Path -Leaf $Folder
    if ($leaf -match '^S-1-') { $sid = $leaf }

    $items = @()
    $seenSuffix = @{}
    foreach ($info in $infoEntries) {
        $suffix = $info.Name.Substring(2)
        $seenSuffix[$suffix] = $true
        $data = $null
        if ($dataBySuffix.ContainsKey($suffix)) { $data = $dataBySuffix[$suffix] }

        $parsed = $null
        try { $parsed = Read-InfoFile $info.FullName } catch { $parsed = $null }

        $flags = @()
        if ($null -eq $data) { $flags += 'DATA-MISSING' }

        if ($null -eq $parsed) {
            $flags += 'INVALID'
            $items += [pscustomobject]@{
                OriginalPath = $null
                Name         = $null
                Drive        = $DriveHint
                DeletedUtc   = $null
                AgeDays      = $null
                SizeBytes    = 0L
                IsFolder     = if ($null -ne $data) { [bool]$data.PSIsContainer } else { $null }
                DataPresent  = ($null -ne $data)
                DataSizeBytes = if ($null -ne $data) { Get-DataSize $data.FullName } else { $null }
                InfoName     = $info.Name
                DataName     = if ($null -ne $data) { $data.Name } else { $null }
                Sid          = $sid
                BinFolder    = $Folder
                Flags        = $flags
            }
            continue
        }

        $driveLetter = $DriveHint
        if ($parsed.Original -match '^([A-Za-z]):') { $driveLetter = $Matches[1].ToUpper() }
        $name = ($parsed.Original -split '[\\/]')[-1]
        if ([string]::IsNullOrEmpty($name)) { $name = $parsed.Original }

        $items += [pscustomobject]@{
            OriginalPath = $parsed.Original
            Name         = $name
            Drive        = $driveLetter
            DeletedUtc   = $parsed.DeletedUtc
            AgeDays      = [Math]::Round(($NowUtc - $parsed.DeletedUtc).TotalDays, 1)
            SizeBytes    = $parsed.SizeBytes
            IsFolder     = if ($null -ne $data) { [bool]$data.PSIsContainer } else { $null }
            DataPresent  = ($null -ne $data)
            DataSizeBytes = if ($null -ne $data) { Get-DataSize $data.FullName } else { $null }
            InfoName     = $info.Name
            DataName     = if ($null -ne $data) { $data.Name } else { $null }
            Sid          = $sid
            BinFolder    = $Folder
            Flags        = $flags
        }
    }

    foreach ($suffix in $dataBySuffix.Keys) {
        if ($seenSuffix.ContainsKey($suffix)) { continue }
        $data = $dataBySuffix[$suffix]
        $dataSize = Get-DataSize $data.FullName
        $items += [pscustomobject]@{
            OriginalPath = $null
            Name         = $null
            Drive        = $DriveHint
            DeletedUtc   = $null
            AgeDays      = $null
            SizeBytes    = if ($null -ne $dataSize) { [long]$dataSize } else { 0L }
            IsFolder     = [bool]$data.PSIsContainer
            DataPresent  = $true
            DataSizeBytes = $dataSize
            InfoName     = $null
            DataName     = $data.Name
            Sid          = $sid
            BinFolder    = $Folder
            Flags        = @('ORPHAN')
        }
    }

    return $items
}

# ---------------- main ----------------

if ($Help) { Show-Usage; exit 0 }

$onWindows = ($env:OS -eq 'Windows_NT')
$nowUtc = [System.DateTime]::UtcNow
if ($Now) {
    try {
        $nowUtc = [System.DateTime]::Parse($Now, [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeUniversal -bor
            [System.Globalization.DateTimeStyles]::AdjustToUniversal)
    } catch {
        Write-Error "recycle-bin-win: cannot parse -Now '$Now' (use e.g. 2026-12-26T09:00:00Z)" -ErrorAction Continue
        exit 2
    }
}

# Normalise -Drive (accept "C,D" from non-PowerShell shells too).
$driveFilter = @()
foreach ($d in @($Drive)) {
    foreach ($part in ($d -split ',')) {
        $p = $part.Trim().TrimEnd(':')
        if ($p -eq '') { continue }
        if ($p -notmatch '^[A-Za-z]$') {
            Write-Error "recycle-bin-win: -Drive expects drive letters, got '$part'" -ErrorAction Continue
            exit 2
        }
        $driveFilter += $p.ToUpper()
    }
}

if ($Top -lt 0) {
    Write-Error 'recycle-bin-win: -Top must be 0 (all) or positive' -ErrorAction Continue
    exit 2
}
$minSizeBytes = $null
if ($MinSize) {
    $minSizeBytes = ConvertTo-Bytes $MinSize
    if ($null -eq $minSizeBytes) {
        Write-Error "recycle-bin-win: cannot parse -MinSize '$MinSize' (use bytes or suffix K/M/G/T)" -ErrorAction Continue
        exit 2
    }
}
if ($Empty -and ($Name -or $OlderThanDays -ge 0 -or $MinSize -or $Top -gt 0 -or $AsJson -or $ExportCsv)) {
    Write-Error 'recycle-bin-win: -Empty cannot be combined with display filters / -AsJson / -ExportCsv (emptying means everything in scope)' -ErrorAction Continue
    exit 2
}
if ($Empty -and $AllUsers -and -not $Path) {
    Write-Error 'recycle-bin-win: -Empty -AllUsers is not supported via Clear-RecycleBin (current user only); use -Path <SID folder> per user instead' -ErrorAction Continue
    exit 2
}

# Resolve scan targets: list of @{ Folder; DriveHint }
$targets = @()
$source = 'live'
if ($Path) {
    $source = 'path'
    foreach ($p in $Path) {
        if (-not (Test-Path -LiteralPath $p -PathType Container)) {
            Write-Error "recycle-bin-win: folder not found: $p" -ErrorAction Continue
            exit 2
        }
        $resolved = (Resolve-Path -LiteralPath $p).Path
        # A $Recycle.Bin folder itself: scan each SID subfolder inside.
        $subBins = @(Get-ChildItem -LiteralPath $resolved -Directory -Force -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '^S-1-' })
        $hasPairs = @(Get-ChildItem -LiteralPath $resolved -Force -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match '^\$[IR]' }).Count -gt 0
        $hint = ''
        if ($resolved -match '^([A-Za-z]):') { $hint = $Matches[1].ToUpper() }
        if ($subBins.Count -gt 0 -and -not $hasPairs) {
            foreach ($sub in $subBins) {
                $targets += @{ Folder = $sub.FullName; DriveHint = $hint }
            }
        } else {
            $targets += @{ Folder = $resolved; DriveHint = $hint }
        }
    }
} else {
    if (-not $onWindows) {
        Write-Error 'recycle-bin-win: live scan needs Windows; use -Path <bin folder> to inspect a copied bin' -ErrorAction Continue
        exit 2
    }
    $currentSid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $drives = @([System.IO.DriveInfo]::GetDrives() |
        Where-Object { $_.DriveType -eq [System.IO.DriveType]::Fixed -and $_.IsReady })
    foreach ($drv in $drives) {
        $letter = $drv.Name.Substring(0, 1).ToUpper()
        if ($driveFilter.Count -gt 0 -and $driveFilter -notcontains $letter) { continue }
        $binRoot = Join-Path $drv.RootDirectory.FullName '$Recycle.Bin'
        if (-not (Test-Path -LiteralPath $binRoot)) { continue }
        if ($AllUsers) {
            foreach ($sub in @(Get-ChildItem -LiteralPath $binRoot -Directory -Force -ErrorAction SilentlyContinue)) {
                $targets += @{ Folder = $sub.FullName; DriveHint = $letter }
            }
        } else {
            $mine = Join-Path $binRoot $currentSid
            if (Test-Path -LiteralPath $mine) {
                $targets += @{ Folder = $mine; DriveHint = $letter }
            }
        }
    }
}

$allItems = @()
foreach ($t in $targets) {
    $allItems += @(Get-BinItems -Folder $t.Folder -DriveHint $t.DriveHint -NowUtc $nowUtc)
}

# Drive filter also applies to -Path scans (by original-path drive).
$scopedItems = $allItems
if ($driveFilter.Count -gt 0) {
    $scopedItems = @($allItems | Where-Object { $driveFilter -contains $_.Drive })
}

# ---------------- empty mode ----------------
if ($Empty) {
    if ($scopedItems.Count -eq 0) {
        if (-not $Quiet) { Write-Output 'Recycle Bin is already empty (nothing in scope).' }
        exit 1
    }
    $totalBytes = 0L
    foreach ($i in $scopedItems) { $totalBytes += $i.SizeBytes }
    $scopeText = if ($driveFilter.Count -gt 0) { "drive(s) $($driveFilter -join ', ')" }
                 elseif ($source -eq 'path') { "folder(s) $($Path -join ', ')" }
                 else { 'all fixed drives' }
    $targetText = "Recycle Bin ($scopeText): $($scopedItems.Count) item(s), $(Format-Size $totalBytes)"

    if ($WhatIfPreference) {
        Write-Output "What if: would empty $targetText"
        exit 0
    }
    if (-not $Force -and -not $PSCmdlet.ShouldProcess($targetText, 'Empty')) {
        Write-Output 'Cancelled - nothing deleted.'
        exit 1
    }

    $failures = 0
    if ($source -eq 'path') {
        foreach ($item in $scopedItems) {
            foreach ($entryName in @($item.InfoName, $item.DataName)) {
                if (-not $entryName) { continue }
                $victim = Join-Path $item.BinFolder $entryName
                try {
                    Remove-Item -LiteralPath $victim -Recurse -Force -ErrorAction Stop
                } catch {
                    $failures++
                    Write-Warning "could not delete $victim : $($_.Exception.Message)"
                }
            }
        }
    } else {
        if (-not (Get-Command Clear-RecycleBin -ErrorAction SilentlyContinue)) {
            Write-Error 'recycle-bin-win: Clear-RecycleBin cmdlet not available on this system' -ErrorAction Continue
            exit 2
        }
        $letters = @($scopedItems | ForEach-Object { $_.Drive } | Sort-Object -Unique |
            Where-Object { $_ -match '^[A-Z]$' })
        foreach ($letter in $letters) {
            try {
                Clear-RecycleBin -DriveLetter $letter -Force -ErrorAction Stop
            } catch {
                $failures++
                Write-Warning "Clear-RecycleBin failed for drive ${letter}: $($_.Exception.Message)"
            }
        }
    }

    if ($failures -gt 0) {
        Write-Output "Emptied with $failures failure(s) - see warnings above."
        exit 2
    }
    if (-not $Quiet) { Write-Output "Emptied $targetText" }
    exit 0
}

# ---------------- list mode ----------------
$shown = $scopedItems
if ($Name) {
    $shown = @($shown | Where-Object { $_.OriginalPath -and $_.OriginalPath -like $Name })
}
if ($OlderThanDays -ge 0) {
    $shown = @($shown | Where-Object { $null -ne $_.AgeDays -and $_.AgeDays -gt $OlderThanDays })
}
if ($null -ne $minSizeBytes) {
    $shown = @($shown | Where-Object { $_.SizeBytes -ge $minSizeBytes })
}

switch ($Sort) {
    'Size' {
        $shown = @($shown | Sort-Object -Property @{ Expression = 'SizeBytes'; Descending = (-not $Ascending) },
            @{ Expression = 'DeletedUtc'; Descending = $true })
    }
    'Name' {
        $shown = @($shown | Sort-Object -Property @{ Expression = { if ($_.Name) { $_.Name } else { '' } }; Descending = [bool]$Ascending })
    }
    default {
        # Deleted: newest first; undated (orphan/invalid) sink to the end.
        $shown = @($shown | Sort-Object -Property @{ Expression = { if ($null -eq $_.DeletedUtc) { 1 } else { 0 } } },
            @{ Expression = 'DeletedUtc'; Descending = (-not $Ascending) })
    }
}
if ($Top -gt 0 -and $shown.Count -gt $Top) { $shown = @($shown[0..($Top - 1)]) }

# Summary always covers the whole scope, not just the filtered view.
$totalBytes = 0L
foreach ($i in $scopedItems) { $totalBytes += $i.SizeBytes }
$driveSummary = @()
foreach ($group in @($scopedItems | Group-Object Drive | Sort-Object Name)) {
    $sum = 0L
    foreach ($i in $group.Group) { $sum += $i.SizeBytes }
    $driveSummary += [pscustomobject]@{
        drive            = $group.Name
        items            = $group.Count
        total_size_bytes = $sum
    }
}
$orphanCount = @($scopedItems | Where-Object { $_.Flags -contains 'ORPHAN' }).Count
$invalidCount = @($scopedItems | Where-Object { $_.Flags -contains 'INVALID' }).Count
$dataMissingCount = @($scopedItems | Where-Object { $_.Flags -contains 'DATA-MISSING' }).Count

if ($ExportCsv) {
    $rows = foreach ($i in $shown) {
        [pscustomobject]@{
            DeletedAt    = if ($null -ne $i.DeletedUtc) { $i.DeletedUtc.ToString('yyyy-MM-ddTHH:mm:ssZ') } else { '' }
            AgeDays      = $i.AgeDays
            SizeBytes    = $i.SizeBytes
            Drive        = $i.Drive
            OriginalPath = $i.OriginalPath
            IsFolder     = $i.IsFolder
            DataPresent  = $i.DataPresent
            Flags        = ($i.Flags -join ';')
            InfoName     = $i.InfoName
            DataName     = $i.DataName
            Sid          = $i.Sid
        }
    }
    if (@($rows).Count -eq 0) {
        'DeletedAt,AgeDays,SizeBytes,Drive,OriginalPath,IsFolder,DataPresent,Flags,InfoName,DataName,Sid' |
            Set-Content -LiteralPath $ExportCsv -Encoding UTF8
    } else {
        @($rows) | Export-Csv -LiteralPath $ExportCsv -NoTypeInformation -Encoding UTF8
    }
}

if ($AsJson) {
    $jsonItems = foreach ($i in $shown) {
        [ordered]@{
            original_path   = $i.OriginalPath
            name            = $i.Name
            drive           = $i.Drive
            deleted_at      = if ($null -ne $i.DeletedUtc) { $i.DeletedUtc.ToString('yyyy-MM-ddTHH:mm:ssZ') } else { $null }
            age_days        = $i.AgeDays
            size_bytes      = $i.SizeBytes
            is_folder       = $i.IsFolder
            data_present    = $i.DataPresent
            data_size_bytes = $i.DataSizeBytes
            info_name       = $i.InfoName
            data_name       = $i.DataName
            sid             = $i.Sid
            flags           = @($i.Flags)
        }
    }
    $doc = [ordered]@{
        source  = $source
        items   = @($jsonItems)
        summary = [ordered]@{
            items            = $scopedItems.Count
            shown            = $shown.Count
            total_size_bytes = $totalBytes
            drives           = @($driveSummary)
            orphans          = $orphanCount
            invalid          = $invalidCount
            data_missing     = $dataMissingCount
        }
    }
    Write-Output ($doc | ConvertTo-Json -Depth 5)
    if ($shown.Count -gt 0) { exit 0 } else { exit 1 }
}

if ($Quiet) {
    Write-Output ("{0} item(s), {1} total" -f $scopedItems.Count, (Format-Size $totalBytes))
    if ($shown.Count -gt 0) { exit 0 } else { exit 1 }
}

if ($scopedItems.Count -eq 0) {
    Write-Output 'Recycle Bin is empty.'
    exit 1
}
if ($shown.Count -eq 0) {
    Write-Output "No items match the filters ($($scopedItems.Count) item(s) in scope)."
    exit 1
}

$header = '{0,-16} {1,7} {2,10} {3,-3} {4}' -f 'Deleted', 'Age', 'Size', 'Drv', 'Original path'
Write-Output $header
Write-Output ('-' * $header.Length)
foreach ($i in $shown) {
    $deletedText = if ($null -ne $i.DeletedUtc) {
        $i.DeletedUtc.ToLocalTime().ToString('yyyy-MM-dd HH:mm')
    } else { '(unknown)' }
    $ageText = if ($null -ne $i.AgeDays) { '{0:0.0}d' -f $i.AgeDays } else { '-' }
    $pathText = if ($i.OriginalPath) { $i.OriginalPath } else { '(unknown - orphan data)' }
    if ($i.IsFolder) { $pathText += '\' }
    if (-not $Full -and $pathText.Length -gt 72) {
        $pathText = '...' + $pathText.Substring($pathText.Length - 69)
    }
    $flagText = if ($i.Flags.Count -gt 0) { '  [' + ($i.Flags -join ', ') + ']' } else { '' }
    Write-Output ('{0,-16} {1,7} {2,10} {3,-3} {4}{5}' -f $deletedText, $ageText,
        (Format-Size $i.SizeBytes), $i.Drive, $pathText, $flagText)
    if ($Detail) {
        $dataText = if ($i.DataName) { $i.DataName } else { '(missing)' }
        $dataSizeText = if ($null -ne $i.DataSizeBytes) { Format-Size $i.DataSizeBytes } else { '-' }
        Write-Output ("{0}info {1}  data {2} ({3} on disk)  sid {4}" -f '    ',
            $(if ($i.InfoName) { $i.InfoName } else { '(missing)' }), $dataText, $dataSizeText,
            $(if ($i.Sid) { $i.Sid } else { '-' }))
    }
}

Write-Output ''
foreach ($d in $driveSummary) {
    $label = if ($d.drive) { "$($d.drive):" } else { '(no drive)' }
    Write-Output ("{0} {1} item(s), {2}" -f $label, $d.items, (Format-Size $d.total_size_bytes))
}
$extra = @()
if ($orphanCount -gt 0) { $extra += "$orphanCount orphan" }
if ($invalidCount -gt 0) { $extra += "$invalidCount invalid" }
if ($dataMissingCount -gt 0) { $extra += "$dataMissingCount data-missing" }
$extraText = if ($extra.Count -gt 0) { ' (' + ($extra -join ', ') + ')' } else { '' }
Write-Output ("Total: {0} item(s), {1}{2}" -f $scopedItems.Count, (Format-Size $totalBytes), $extraText)
if ($shown.Count -lt $scopedItems.Count) {
    Write-Output ("Showing {0} of {1} (filters/-Top applied)." -f $shown.Count, $scopedItems.Count)
}
exit 0
