# Shortcut Drive Remapper (v1.1)
#
# Recursively finds Windows shortcut (.lnk) files under a search root and rewrites
# paths that begin with one drive letter so they begin with another (e.g. X:\ -> P:\).
#
# Input:
#   At startup the script prompts for the search location, the old drive letter, and
#   the new drive letter. Press Enter at any prompt to accept the default in [brackets].
#   Drive letters may be typed as P, P:, or P:\ and are normalized to the form P:.
#
# Scope:
#   - By default ONLY TargetPath is changed.
#   - WorkingDirectory and IconLocation can be enabled separately in the configuration.
#   - Arguments, hotkeys, window style, and description are never modified.
#
# Safety features:
#   - Dry run is ON by default (nothing is modified until $DryRun = $false).
#   - Before a shortcut is modified, its attributes and timestamps are recorded and
#     the file is backed up and verified by SHA-256 hash. If the backup fails, the
#     shortcut is left untouched.
#   - If saving or verification fails, the original file is restored from the backup,
#     verified by hash, and its recorded attributes and timestamps are reapplied.
#   - The CSV log is flushed after every row, so it survives an interrupted run.
#   - Folders that cannot be scanned are logged and reported, not silently ignored.
#   - Verbose per-shortcut console output.
#
# Output (in a timestamped folder under $OutputBase):
#   changes.csv   one row per property change, scan error, or failure
#   backup\       copies of modified shortcuts, mirroring their folder paths under $Root
#
# Exit codes:
#   0 = clean run
#   1 = one or more shortcuts failed, or some folders could not be scanned
#   2 = a rollback failed (a shortcut may need manual restoration from backup)

$ErrorActionPreference = "Continue"

# ---------------- CONFIGURATION ----------------

# Defaults offered at the startup prompts (press Enter to accept)
$DefaultRoot     = "D:\"
$DefaultOldDrive = "X:"
$DefaultNewDrive = "P:"

# Preview only. Set to $false once the dry-run output looks right.
$DryRun = $true

# Which shortcut properties to remap
$RemapTarget           = $true
$RemapWorkingDirectory = $false
$RemapIcon             = $false

# Base folder for backups and CSV logs (each run creates its own timestamped subfolder).
# This entire folder is excluded from scans.
$OutputBase = Join-Path $env:USERPROFILE "ShortcutRemap"

# ------------------------------------------------

# Statistics
$script:Scanned        = 0
$script:Matched        = 0   # shortcuts with at least one matching property
$script:WouldUpdate    = 0   # dry run only
$script:Updated        = 0
$script:Failed         = 0   # any shortcut that could not be updated (includes rollback failures)
$script:RolledBack     = 0
$script:RollbackFailed = 0   # CRITICAL: restore failed; shortcut may need manual repair
$script:Skipped        = 0   # empty/unsupported shortcuts
$script:Unchanged      = 0   # nothing matched the old drive
$script:ScanErrors     = 0

$StartTime = Get-Date
$Stamp     = $StartTime.ToString('yyyyMMdd-HHmmss')
$OutDir    = Join-Path $OutputBase $Stamp
$OutputBaseFull = [System.IO.Path]::GetFullPath($OutputBase).TrimEnd('\') + '\'
# Output base as a full path with a trailing backslash, used to exclude it from scans
$OutputBaseFull = [System.IO.Path]::GetFullPath($OutputBase).TrimEnd('\') + '\'
$BackupDir = Join-Path $OutDir 'backup'
$LogPath   = Join-Path $OutDir 'changes.csv'
$script:LogWriter = $null

# Logging (console)
function Write-Info       { param([string]$Message) Write-Host "[INFO] $Message" -ForegroundColor Cyan }
function Write-Success    { param([string]$Message) Write-Host "[OK]   $Message" -ForegroundColor Green }
function Write-WarningLog { param([string]$Message) Write-Host "[SKIP] $Message" -ForegroundColor Yellow }
function Write-ErrorLog   { param([string]$Message) Write-Host "[FAIL] $Message" -ForegroundColor Red }

# Logging (CSV, flushed on every row)
function ConvertTo-CsvField {
    param($Value)
    return '"' + (([string]$Value) -replace '"', '""') + '"'
}

function Add-LogRow {
    param($Shortcut, $Property, $Old, $New, $Status)
    if ($null -eq $script:LogWriter) { return }
    $fields = @(
        (Get-Date).ToString('s'), $Shortcut, $Property, $Old, $New, $Status
    ) | ForEach-Object { ConvertTo-CsvField $_ }
    try { $script:LogWriter.WriteLine(($fields -join ',')) } catch { }
}

# Returns the remapped path, or $null if the value does not start with the old drive.
function Convert-DrivePath {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    if ($Value.StartsWith($OldPrefix, [StringComparison]::OrdinalIgnoreCase)) {
        return $NewPrefix + $Value.Substring($OldPrefix.Length)
    }
    return $null
}

# Icon locations look like "X:\path\file.dll,3". Split on the LAST comma.
function Convert-IconLocation {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $idx = $Value.LastIndexOf(',')
    if ($idx -ge 0) {
        $path  = $Value.Substring(0, $idx)
        $index = $Value.Substring($idx)          # includes the comma
    } else {
        $path  = $Value
        $index = ',0'
    }
    $newPath = Convert-DrivePath $path
    if ($null -eq $newPath) { return $null }
    return $newPath + $index
}

# Copies a shortcut into the backup folder (mirroring its path under $Root) and
# verifies the copy by SHA-256 hash.
# Returns the backup path on success, $null on failure.
function Backup-Shortcut {
    param([System.IO.FileInfo]$File)
    try {
        $relative     = $File.FullName.Substring($RootTrimmed.Length).TrimStart('\')
        $backupPath   = Join-Path $BackupDir $relative
        $backupFolder = Split-Path -Parent $backupPath
        New-Item -ItemType Directory -Path $backupFolder -Force -ErrorAction Stop | Out-Null
        Copy-Item -LiteralPath $File.FullName -Destination $backupPath -Force -ErrorAction Stop

        $h1 = (Get-FileHash -LiteralPath $File.FullName -Algorithm SHA256 -ErrorAction Stop).Hash
        $h2 = (Get-FileHash -LiteralPath $backupPath    -Algorithm SHA256 -ErrorAction Stop).Hash
        if ($h1 -ne $h2) { return $null }
        return $backupPath
    }
    catch {
        Write-Host "       Backup error: $($_.Exception.Message)"
        return $null
    }
}

# Restores a shortcut from its backup, verifies contents by hash, then reapplies the
# original attributes and timestamps captured before modification.
# Returns $true if the file contents were restored and verified.
# A metadata problem alone prints a warning but does not count as a failed restore.
function Restore-Shortcut {
    param([System.IO.FileInfo]$File, [string]$BackupPath, $Meta)
    try {
        Copy-Item -LiteralPath $BackupPath -Destination $File.FullName -Force -ErrorAction Stop
        $h1 = (Get-FileHash -LiteralPath $File.FullName -Algorithm SHA256 -ErrorAction Stop).Hash
        $h2 = (Get-FileHash -LiteralPath $BackupPath    -Algorithm SHA256 -ErrorAction Stop).Hash
        if ($h1 -ne $h2) { return $false }
    }
    catch {
        Write-Host "       Restore error: $($_.Exception.Message)"
        return $false
    }

    try {
        # Clear attributes first so timestamps can be set even if the original was read-only
        [System.IO.File]::SetAttributes($File.FullName, [System.IO.FileAttributes]::Normal)
        [System.IO.File]::SetCreationTimeUtc($File.FullName,   $Meta.Created)
        [System.IO.File]::SetLastWriteTimeUtc($File.FullName,  $Meta.Written)
        [System.IO.File]::SetLastAccessTimeUtc($File.FullName, $Meta.Accessed)
        [System.IO.File]::SetAttributes($File.FullName, $Meta.Attributes)
    }
    catch {
        Write-WarningLog "Contents restored, but original timestamps/attributes could not be fully reapplied: $($_.Exception.Message)"
    }
    return $true
}

# ---------------- PROMPTS ----------------

# Prompts for a drive letter. Accepts P, P:, or P:\ and returns it as "P:".
function Read-DriveLetter {
    param([string]$Prompt, [string]$Default)
    while ($true) {
        $answer = Read-Host "$Prompt [$Default]"
        if ([string]::IsNullOrWhiteSpace($answer)) { $answer = $Default }
        $answer = $answer.Trim().Trim('"')
        if ($answer -match '^([A-Za-z]):?\\?$') {
            return ($Matches[1].ToUpper() + ':')
        }
        Write-ErrorLog "Enter a single drive letter, for example P or P:"
    }
}

# Prompts for the search location and re-prompts until the folder exists.
# A bare drive such as "X:" is treated as the drive root "X:\".
function Read-RootPath {
    param([string]$Prompt, [string]$Default)
    while ($true) {
        $answer = Read-Host "$Prompt [$Default]"
        if ([string]::IsNullOrWhiteSpace($answer)) { $answer = $Default }
        $answer = $answer.Trim().Trim('"')
        if ($answer -match '^[A-Za-z]:$') { $answer += '\' }
        if (Test-Path -LiteralPath $answer -PathType Container) {
            return $answer
        }
        Write-ErrorLog "Folder does not exist or is not accessible: $answer"
    }
}

# ---------------- VALIDATION ----------------

Write-Host ""
Write-Host "========================================"
Write-Host "       SHORTCUT DRIVE REMAPPER v1.1"
Write-Host "========================================"
Write-Host ""

Write-Host "Press Enter at a prompt to accept the default shown in [brackets]."
Write-Host ""

$Root      = Read-RootPath    "Search location"                                          $DefaultRoot
$OldDrive  = Read-DriveLetter "Old drive (shortcuts pointing here will be changed)"      $DefaultOldDrive
$NewDrive  = Read-DriveLetter "New drive"                                                $DefaultNewDrive

$OldPrefix = $OldDrive.TrimEnd('\') + '\'
$NewPrefix = $NewDrive.TrimEnd('\') + '\'

Write-Host ""
Write-Info "Search location: $Root"
Write-Info "Old drive:       $OldPrefix"
Write-Info "New drive:       $NewPrefix"
Write-Info "Dry run:         $DryRun"
Write-Info "Remap:           Target=$RemapTarget WorkingDir=$RemapWorkingDirectory Icon=$RemapIcon"
Write-Info "Output folder:   $OutDir"
Write-Host ""

if (-not (Test-Path -LiteralPath $Root -PathType Container)) {
    Write-ErrorLog "Search location does not exist: $Root"
    exit 1
}

if ($OldPrefix -notmatch '^[A-Za-z]:\\$' -or
    $NewPrefix -notmatch '^[A-Za-z]:\\$') {
    Write-ErrorLog "Invalid drive letter configuration."
    exit 1
}

if ($OldPrefix -ieq $NewPrefix) {
    Write-ErrorLog "Old and new drives are identical."
    exit 1
}

if (-not ($RemapTarget -or $RemapWorkingDirectory -or $RemapIcon)) {
    Write-ErrorLog "Nothing to remap: all property toggles are off."
    exit 1
}

if ($DryRun) {
    Write-WarningLog "DRY RUN ENABLED - No shortcuts will be modified."
}

# Output folder and incremental CSV log
try {
    New-Item -ItemType Directory -Path $OutDir -Force -ErrorAction Stop | Out-Null
    $utf8 = New-Object System.Text.UTF8Encoding($true)
    $script:LogWriter = New-Object System.IO.StreamWriter($LogPath, $false, $utf8)
    $script:LogWriter.AutoFlush = $true
    $script:LogWriter.WriteLine('"Timestamp","Shortcut","Property","OldValue","NewValue","Status"')
}
catch {
    Write-ErrorLog "Could not create output folder or log: $OutDir"
    Write-ErrorLog $_.Exception.Message
    exit 1
}

# ---------------- INITIALIZE ----------------

try {
    $Shell = New-Object -ComObject WScript.Shell
}
catch {
    Write-ErrorLog "Could not initialize Windows shortcut handler."
    Write-ErrorLog $_.Exception.Message
    $script:LogWriter.Close()
    exit 1
}

# Search root without a trailing backslash; used to compute relative backup paths
$RootTrimmed = $Root.TrimEnd('\')

# ---------------- SCAN ----------------

try {
    Write-Info "Searching recursively for .lnk files..."

    $ScanErrs = $null
    $Files = @(
        Get-ChildItem -LiteralPath $Root -Filter "*.lnk" -File -Recurse -Force `
            -ErrorAction SilentlyContinue -ErrorVariable ScanErrs |
        Where-Object {
            $_.Extension -ieq '.lnk' -and
            -not $_.FullName.StartsWith($OutputBaseFull, [StringComparison]::OrdinalIgnoreCase)
        }
    )

    # Log inaccessible locations; shortcuts inside them are not processed
    foreach ($err in @($ScanErrs)) {
        $script:ScanErrors++
        $target = if ($err.TargetObject) { [string]$err.TargetObject } else { '(unknown)' }
        Add-LogRow $target 'ScanError' '' '' $err.Exception.Message
        Write-ErrorLog "Could not access: $target"
    }

    Write-Info "Found $($Files.Count) shortcut(s). Scan errors: $($script:ScanErrors)"
    Write-Host ""

    foreach ($File in $Files) {
        $script:Scanned++
        Write-Host "[$($script:Scanned)] $($File.FullName)"

        try {
            $Shortcut = $Shell.CreateShortcut($File.FullName)

            # Build the list of proposed changes (property, old value, new value)
            $Changes = @()

            if ($RemapTarget) {
                $old = $Shortcut.TargetPath
                $new = Convert-DrivePath $old
                if ($new) { $Changes += [pscustomobject]@{ Property = 'TargetPath'; Old = $old; New = $new } }
            }
            if ($RemapWorkingDirectory) {
                $old = $Shortcut.WorkingDirectory
                $new = Convert-DrivePath $old
                if ($new) { $Changes += [pscustomobject]@{ Property = 'WorkingDirectory'; Old = $old; New = $new } }
            }
            if ($RemapIcon) {
                $old = $Shortcut.IconLocation
                $new = Convert-IconLocation $old
                if ($new) { $Changes += [pscustomobject]@{ Property = 'IconLocation'; Old = $old; New = $new } }
            }

            if ($Changes.Count -eq 0) {
                if ([string]::IsNullOrWhiteSpace($Shortcut.TargetPath) -and
                    [string]::IsNullOrWhiteSpace($Shortcut.WorkingDirectory) -and
                    [string]::IsNullOrWhiteSpace($Shortcut.IconLocation)) {
                    $script:Skipped++
                    Add-LogRow $File.FullName '-' '' '' 'Skipped (empty/unsupported)'
                    Write-WarningLog "Empty/unsupported shortcut (e.g. special shell object)."
                } else {
                    $script:Unchanged++
                    Write-Host "       No matching paths. Target: $($Shortcut.TargetPath)"
                }
                continue
            }

            $script:Matched++

            Write-Host ""
            Write-Info "Matching shortcut found:"
            foreach ($c in $Changes) {
                Write-Host "       $($c.Property)"
                Write-Host "         Old: $($c.Old)"
                Write-Host "         New: $($c.New)"
            }

            if ($DryRun) {
                $script:WouldUpdate++
                foreach ($c in $Changes) { Add-LogRow $File.FullName $c.Property $c.Old $c.New 'DryRun' }
                Write-WarningLog "Dry run: update not applied."
                Write-Host ""
                continue
            }

            # --- Record original metadata, then make the mandatory verified backup ---
            $File.Refresh()
            $Meta = [pscustomobject]@{
                Attributes = $File.Attributes
                Created    = $File.CreationTimeUtc
                Written    = $File.LastWriteTimeUtc
                Accessed   = $File.LastAccessTimeUtc
            }
            $BackupPath = Backup-Shortcut $File
            if (-not $BackupPath) {
                $script:Failed++
                foreach ($c in $Changes) { Add-LogRow $File.FullName $c.Property $c.Old $c.New 'BackupFailed - shortcut NOT modified' }
                Write-ErrorLog "Backup failed. Shortcut was NOT modified."
                Write-Host ""
                continue
            }

            # --- Apply changes in memory, save once, then re-read to verify ---
            $Problem = $null
            try {
                foreach ($c in $Changes) { $Shortcut.($c.Property) = $c.New }
                $Shortcut.Save()

                $Verify = $Shell.CreateShortcut($File.FullName)
                foreach ($c in $Changes) {
                    $actual = $Verify.($c.Property)
                    if ($actual -ine $c.New) {
                        $Problem = "Verification failed for $($c.Property). Expected: $($c.New) Actual: $actual"
                        break
                    }
                }
            }
            catch {
                $Problem = "Save error: $($_.Exception.Message)"
            }

            if (-not $Problem) {
                $script:Updated++
                foreach ($c in $Changes) { Add-LogRow $File.FullName $c.Property $c.Old $c.New 'Updated' }
                Write-Success "Shortcut successfully updated."
                Write-Host ""
                continue
            }

            # --- Save or verification failed: restore the original from backup ---
            $script:Failed++
            Write-ErrorLog $Problem
            Write-Info "Restoring original shortcut from backup..."

            if (Restore-Shortcut $File $BackupPath $Meta) {
                $script:RolledBack++
                foreach ($c in $Changes) { Add-LogRow $File.FullName $c.Property $c.Old $c.New "RolledBack ($Problem)" }
                Write-WarningLog "Original shortcut restored."
            }
            else {
                $script:RollbackFailed++
                foreach ($c in $Changes) { Add-LogRow $File.FullName $c.Property $c.Old $c.New "ROLLBACK FAILED - restore manually from $BackupPath ($Problem)" }
                Write-ErrorLog "ROLLBACK FAILED. Restore manually from: $BackupPath"
            }
            Write-Host ""
        }
        catch {
            $script:Failed++
            Add-LogRow $File.FullName '-' '' '' "Error: $($_.Exception.Message)"
            Write-ErrorLog "Could not process shortcut."
            Write-Host "       $($_.Exception.Message)"
            Write-Host ""
        }
    }
}
catch {
    Write-ErrorLog "Unexpected error during scan: $($_.Exception.Message)"
    Add-LogRow '-' 'FatalError' '' '' $_.Exception.Message
}
finally {
    if ($Shell) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Shell)
    }
    if ($script:LogWriter) {
        $script:LogWriter.Flush()
        $script:LogWriter.Close()
    }
}

# ---------------- SUMMARY ----------------

$Elapsed = (Get-Date) - $StartTime

Write-Host ""
Write-Host "========================================"
Write-Host "             FINAL SUMMARY"
Write-Host "========================================"

Write-Host "Search location:      $Root"
Write-Host "Drive replacement:    $OldPrefix -> $NewPrefix"
Write-Host ""

Write-Host "Shortcuts scanned:    $script:Scanned"
Write-Host "Matching shortcuts:   $script:Matched"
if ($DryRun) {
    Write-Host "Would update:         $script:WouldUpdate" -ForegroundColor Yellow
} else {
    Write-Host "Successfully updated: $script:Updated" -ForegroundColor Green
}
Write-Host "Unchanged:            $script:Unchanged"
Write-Host "Skipped:              $script:Skipped"
Write-Host "Failed:               $script:Failed" -ForegroundColor Red
Write-Host "  Rolled back:        $script:RolledBack"
Write-Host "  ROLLBACK FAILED:    $script:RollbackFailed" -ForegroundColor Red
Write-Host "Inaccessible paths:   $script:ScanErrors" -ForegroundColor Yellow

Write-Host ""
Write-Host "CSV log:              $LogPath"
if (-not $DryRun -and ($script:Updated + $script:Failed) -gt 0) {
    Write-Host "Backups:              $BackupDir"
}
Write-Host "Elapsed time:         $($Elapsed.ToString('hh\:mm\:ss'))"
Write-Host "========================================"

if ($script:ScanErrors -gt 0) {
    Write-WarningLog "Some folders could not be scanned; shortcuts inside them were NOT processed. See the CSV log."
}
if ($script:RollbackFailed -gt 0) {
    Write-ErrorLog "One or more shortcuts could not be restored automatically. See the CSV log."
}
if ($DryRun) {
    Write-WarningLog "Dry run completed. No shortcuts were modified."
    Write-WarningLog 'Set $DryRun = $false to apply the changes.'
}

Write-Host ""

# Exit code: 2 = rollback failed, 1 = failures or inaccessible folders, 0 = clean
if     ($script:RollbackFailed -gt 0) { exit 2 }
elseif ($script:Failed -gt 0 -or $script:ScanErrors -gt 0) { exit 1 }
else                                  { exit 0 }