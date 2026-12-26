# recycle-bin-win

List (and optionally empty) the Windows Recycle Bin from the command
line — per drive, with sizes, ages, and a summary of how much space
the bin is actually holding.

It reads the Recycle Bin storage directly. Every deleted item is a
pair of files in `<Drive>:\$Recycle.Bin\<SID>\`: a `$Ixxxxxx` metadata
file (original path, original size, deletion time) and a `$Rxxxxxx`
data file/folder with the content. This script parses the `$I` files
itself — both format v1 (Vista–8) and v2 (Windows 10/11) — so it can
also inspect a copied/exported bin folder with `-Path`, on any OS
where PowerShell runs.

Problems are flagged instead of hidden:

| Flag | Meaning |
|---|---|
| `DATA-MISSING` | `$I` metadata exists but the `$R` data is gone |
| `ORPHAN` | `$R` data exists but its `$I` metadata is gone (original path unknown; size measured on disk) |
| `INVALID` | `$I` file too short or unknown format version |

## Install

No install needed — one script, PowerShell 5.1+ / 7+:

```powershell
git clone https://github.com/ardi969/recycle-bin-win.git
cd recycle-bin-win
.\recycle-bin-win.ps1
```

If script execution is blocked: `powershell -ExecutionPolicy Bypass -File .\recycle-bin-win.ps1`

## Usage

```powershell
# Current user's bin on all fixed drives (default)
.\recycle-bin-win.ps1

# Only drive C:, deleted more than 30 days ago, biggest first
.\recycle-bin-win.ps1 -Drive C -OlderThanDays 30 -Sort Size

# Search by original path, JSON for scripts
.\recycle-bin-win.ps1 -Name '*Downloads*' -AsJson

# Every user's bin (needs admin to read other users' folders)
.\recycle-bin-win.ps1 -AllUsers

# Empty drive D:'s bin (asks first; -Force skips, -WhatIf previews)
.\recycle-bin-win.ps1 -Empty -Drive D
.\recycle-bin-win.ps1 -Empty -WhatIf

# Inspect a copied bin folder (a SID folder, or a whole $Recycle.Bin)
.\recycle-bin-win.ps1 -Path D:\copied-bin -Detail
```

Options: `-Drive C,D`, `-AllUsers`, `-Name WILDCARD`,
`-OlderThanDays N`, `-MinSize 10M` (suffix K/M/G/T, 1024-based),
`-Sort Deleted|Size|Name`, `-Ascending`, `-Top N`, `-Detail`
(`$I`/`$R` names, on-disk size, SID), `-Full` (don't truncate long
paths), `-AsJson`, `-ExportCsv FILE`, `-Quiet` (one-line summary),
`-Empty`, `-Force`, `-WhatIf`, `-Path FOLDER`.

The per-drive summary always covers the whole bin in scope, even when
filters narrow the listing. `-Empty` cannot be combined with display
filters — emptying always means everything in scope. Live emptying
uses `Clear-RecycleBin` (current user only); with `-Path`, the
`$I`/`$R` pairs in that folder are deleted directly.

Exit codes: `0` items found / emptied, `1` bin empty or nothing
matched (or nothing to empty / cancelled), `2` usage error or
scan/deletion failure.

## Example

Real output against a fixture bin folder (times shown in local time):

```
Deleted              Age       Size Drv Original path
-----------------------------------------------------
2026-12-25 16:36    1.0d    2.0 GiB C   C:\temp\ubuntu-24.04.iso  [DATA-MISSING]
2026-12-20 17:00    6.0d  200.0 KiB C   C:\Users\hamdan\Documents\report-draft.docx
2026-11-01 15:00   55.1d    5.0 MiB D   D:\photos\old-trip\
(unknown)              -    4.9 KiB     (unknown - orphan data)  [ORPHAN]

(no drive) 1 item(s), 4.9 KiB
C: 2 item(s), 2.0 GiB
D: 1 item(s), 5.0 MiB
Total: 4 item(s), 2.0 GiB (1 orphan, 1 data-missing)
```

## Notes / honesty

- **Belum diuji di Windows asli** (not yet tested on real Windows).
  The `$I` parser and all listing/filter/empty logic are tested with
  byte-built fixtures under PowerShell 7.4.6 on Linux
  (`tests/smoke.ps1`, 33 checks). The live-scan path (enumerating
  fixed drives, current-user SID) and `Clear-RecycleBin` follow the
  standard Windows APIs but have not been run on a real Windows box.
- Sizes come from the `$I` header (the size Windows recorded at
  deletion). For folders that number can differ from the current
  on-disk total; `-Detail` shows both.
- Restore is deliberately not implemented — use Explorer's
  "Restore" so Windows handles name collisions and permissions.
- Deleting `$I`/`$R` pairs by hand (the `-Path -Empty` mode) is for
  copied bins and admin cleanup; for your own live bin prefer the
  default `Clear-RecycleBin` route.

## Tests

```powershell
pwsh -File tests/smoke.ps1
```

Builds fixture `$I`/`$R` pairs (v1 + v2, folder, data-missing,
orphan, invalid) and checks parsing, filters, sorting, JSON/CSV,
empty-bin handling, `-Empty -WhatIf`/`-Force`, and exit codes.

## License

MIT — see [LICENSE](LICENSE).
