# Shortcut Path Remapper (v1.4.2)
#
# Recursively finds Windows shortcut (.lnk) files under a search root and rewrites
# paths that begin with one prefix so they begin with another. A prefix can be a
# whole drive (X:\ -> P:\) or a full folder path
# (C:\Users\jfantin\Documents\Archive\ -> P:\test\).
#
# Input:
#   At startup the script prompts for the search location, the old path/drive, and
#   the new path/drive. Press Enter at any prompt to accept the default in [brackets].
#   Drive letters may be typed as P, P:, or P:\. Full paths (C:\folder\sub or
#   \\server\share\sub) are also accepted. Prefixes are normalized to end with a
#   backslash, and only whole folder names match (C:\foo will not match C:\foobar).
#
# Scope:
#   - TargetPath and WorkingDirectory ("Start in") are changed by default.
#   - IconLocation can be enabled separately in the configuration.
#   - Arguments, hotkeys, window style, and description are never modified.
#
# Safety features:
#   - Dry run is ON by default (nothing is modified until $DryRun = $false).
#   - Before a shortcut is modified, its attributes and timestamps are recorded and
#     the file is backed up and verified by SHA-256 hash. If the backup fails, the
#     shortcut is left untouched.
#   - After a successful update, the original attributes and timestamps are reapplied
#     so "Date modified" does not change. If that step fails, the update is kept and
#     the problem is noted in the Status column of changes.csv.
#   - If saving or verification fails, the original file is restored from the backup,
#     verified by hash, and its recorded attributes and timestamps are reapplied.
#   - The CSV log and manifest are flushed after every row, so they survive an interrupted run.
#   - Folders that cannot be scanned are logged and reported, not silently ignored.
#   - Verbose per-shortcut console output.
#
# Output (in a timestamped folder under $OutputBase):
#   changes.csv          one row per property change, scan error, or failure
#   backup-manifest.csv  maps each backed-up shortcut to its backup file, SHA-256, and metadata
#   errors.txt           plain-text list of every failure and the reason (created only when
#                        something fails; one line per problem, flushed as it happens)
#   backup\              flat, sequentially named copies; changes.csv maps each original path to its backup
#
# Exit codes:
#   0 = clean run
#   1 = one or more shortcuts failed, or some folders could not be scanned
#   2 = a rollback failed (a shortcut may need manual restoration from backup)

$ErrorActionPreference = "Continue"

# ---------------- CONFIGURATION ----------------

# Defaults offered at the startup prompts (press Enter to accept).
# Old/New can be a drive ("X:") or a full folder path ("C:\Users\me\Docs\").
$DefaultRoot = "D:\"
$DefaultOld  = "X:"
$DefaultNew  = "P:"

# Preview only. Set to $false once the dry-run output looks right.
$DryRun = $true

# Which shortcut properties to remap
$RemapTarget           = $true
$RemapWorkingDirectory = $true    # "Start in" field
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
# Output base as a full path with a trailing backslash, used to exclude it from scans
$OutputBaseFull = [System.IO.Path]::GetFullPath($OutputBase).TrimEnd('\') + '\'
$BackupDir      = Join-Path $OutDir 'backup'
$script:BackupDirReady = $false
$LogPath        = Join-Path $OutDir 'changes.csv'
$ManifestPath   = Join-Path $OutDir 'backup-manifest.csv'
$ErrorPath      = Join-Path $OutDir 'errors.txt'

$script:LogWriter      = $null
$script:ManifestWriter = $null
$script:ErrWriter      = $null

$script:LogWriteFailed      = $false
$script:ManifestWriteFailed = $false
$script:ErrorLogWriteFailed = $false

$script:LogWriteError      = ''
$script:ManifestWriteError = ''
$script:ErrorLogWriteError = ''

$script:LastBackupError  = ''
$script:LastBackupPath   = ''
$script:BackupSequence   = 0
$script:LastRestoreError = ''
$script:ErrorEntries     = 0

# Logging (console)
function Write-Info       { param([string]$Message) Write-Host "[INFO] $Message" -ForegroundColor Cyan }
function Write-Success    { param([string]$Message) Write-Host "[OK]   $Message" -ForegroundColor Green }
function Write-WarningLog { param([string]$Message) Write-Host "[SKIP] $Message" -ForegroundColor Yellow }
function Write-ErrorLog   { param([string]$Message) Write-Host "[FAIL] $Message" -ForegroundColor Red }

function Release-ComObject {
    param($Obj)
    if ($null -ne $Obj -and [System.Runtime.InteropServices.Marshal]::IsComObject($Obj)) {
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Obj) } catch { }
    }
}

function Get-MetadataFields {
    param($Meta)
    if ($null -eq $Meta) { return '' }
    return "Attr=$($Meta.Attributes);Created=$($Meta.Created.ToString('o'));Written=$($Meta.Written.ToString('o'));Accessed=$($Meta.Accessed.ToString('o'))"
}

# Logging (CSV, flushed on every row)
function ConvertTo-CsvField {
    param($Value)
    return '"' + (([string]$Value) -replace '"', '""') + '"'
}

function Add-LogRow {
    param($Shortcut, $Property, $Old, $New, $Status, $BackupFile = '', $MetadataSummary = '')
    if ($null -eq $script:LogWriter) { return $false }
    $fields = @(
        (Get-Date).ToString('s'), $Shortcut, $Property, $Old, $New, $Status, $BackupFile, $MetadataSummary
    ) | ForEach-Object { ConvertTo-CsvField $_ }
    try {
        $script:LogWriter.WriteLine(($fields -join ','))
        return $true
    }
    catch {
        $script:LogWriteFailed = $true
        $script:LogWriteError  = $_.Exception.Message
        return $false
    }
}

function Add-ManifestRow {
    param([string]$OriginalPath, [string]$BackupFile, [string]$Sha256, $Meta)
    if ($null -eq $script:ManifestWriter) { return $false }
    $fields = @(
        (Get-Date).ToString('s'),
        $OriginalPath,
        $BackupFile,
        $Sha256,
        $Meta.Attributes,
        $Meta.Created.ToString('o'),
        $Meta.Written.ToString('o'),
        $Meta.Accessed.ToString('o')
    ) | ForEach-Object { ConvertTo-CsvField $_ }
    try {
        $script:ManifestWriter.WriteLine(($fields -join ','))
        return $true
    }
    catch {
        $script:ManifestWriteFailed = $true
        $script:ManifestWriteError  = $_.Exception.Message
        return $false
    }
}

# Plain-text error log. The file is created on the first entry, so a clean run
# leaves no errors.txt. Format: timestamp | STAGE | shortcut or folder | reason
function Add-ErrorEntry {
    param([string]$Stage, [string]$Path, [string]$Reason)
    $script:ErrorEntries++
    try {
        if ($null -eq $script:ErrWriter) {
            $utf8 = New-Object System.Text.UTF8Encoding($true)
            $script:ErrWriter = New-Object System.IO.StreamWriter($ErrorPath, $true, $utf8)
            $script:ErrWriter.AutoFlush = $true
        }
        $line = '{0} | {1} | {2} | {3}' -f (Get-Date).ToString('s'), $Stage, $Path, ($Reason -replace '\s+', ' ')
        $script:ErrWriter.WriteLine($line)
    }
    catch {
        $script:ErrorLogWriteFailed = $true
        $script:ErrorLogWriteError  = $_.Exception.Message
    }
}

# Returns the remapped path, or $null if the value does not start with the old prefix.
# Also handles a value that is exactly the old folder with no trailing backslash
# (e.g. a "Start in" of "X:" or "C:\Users\me\Docs").
function Convert-DrivePath {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    if ($Value -ieq $OldBare) { return $NewBare }     # exact folder, no trailing slash
    if ($Value.StartsWith($OldPrefix, [StringComparison]::OrdinalIgnoreCase)) {
        return $NewPrefix + $Value.Substring($OldPrefix.Length)
    }
    return $null
}

# Icon locations look like "X:\path\file.dll,3". Split on the LAST comma only when
# the trailing segment is a valid icon index (optional minus sign followed by digits).
function Convert-IconLocation {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return $null }
    $idx = $Value.LastIndexOf(',')
    if ($idx -ge 0) {
        $candidateIndex = $Value.Substring($idx + 1).Trim()
        if ($candidateIndex -match '^-?\d+$') {
            $path  = $Value.Substring(0, $idx)
            $index = ',' + $candidateIndex
        } else {
            $path  = $Value
            $index = ',0'
        }
    } else {
        $path  = $Value
        $index = ',0'
    }
    $newPath = Convert-DrivePath $path
    if ($null -eq $newPath) { return $null }
    return $newPath + $index
}

function Get-FileHashHex {
    param([string]$LiteralPath)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $stream = [System.IO.File]::Open($LiteralPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        try {
            $bytes = $sha.ComputeHash($stream)
            return ([System.BitConverter]::ToString($bytes) -replace '-', '').ToUpperInvariant()
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $sha.Dispose()
    }
}

function Ensure-BackupDirectory {
    if (-not $script:BackupDirReady) {
        New-Item -ItemType Directory -Path $BackupDir -Force -ErrorAction Stop | Out-Null
        $script:BackupDirReady = $true
    }
}

# Copies a shortcut into a flat backup folder using a sequential filename,
# then verifies the copy by SHA-256 hash. Returns backup info object or $null.
function Backup-Shortcut {
    param([System.IO.FileInfo]$File, $Meta)

    $script:LastBackupError = ''
    $script:LastBackupPath  = ''
    $script:BackupSequence++
    $backupName = '{0:D6}.lnk' -f $script:BackupSequence
    $backupPath = Join-Path $BackupDir $backupName
    $script:LastBackupPath = $backupPath

    try {
        Ensure-BackupDirectory
        Copy-Item -LiteralPath $File.FullName -Destination $backupPath -Force -ErrorAction Stop

        $h1 = Get-FileHashHex -LiteralPath $File.FullName
        $h2 = Get-FileHashHex -LiteralPath $backupPath
        if ($h1 -ne $h2) {
            $script:LastBackupError = 'Backup copy did not match the original (SHA-256 mismatch)'
            return $null
        }

        [void](Add-ManifestRow -OriginalPath $File.FullName -BackupFile $backupName -Sha256 $h2 -Meta $Meta)

        return [pscustomobject]@{
            Path = $backupPath
            Name = $backupName
            Hash = $h2
        }
    }
    catch {
        $script:LastBackupError = $_.Exception.Message
        Write-Host "       Backup error: $($_.Exception.Message)"
        return $null
    }
}

# Reapplies attributes and timestamps captured before modification.
# Throws on failure; callers decide how to handle it.
function Set-FileMetadata {
    param([string]$Path, $Meta)
    [System.IO.File]::SetAttributes($Path, [System.IO.FileAttributes]::Normal)
    [System.IO.File]::SetCreationTimeUtc($Path,   $Meta.Created)
    [System.IO.File]::SetLastWriteTimeUtc($Path,  $Meta.Written)
    [System.IO.File]::SetLastAccessTimeUtc($Path, $Meta.Accessed)
    [System.IO.File]::SetAttributes($Path, $Meta.Attributes)
}

# Restores a shortcut from its backup, verifies contents by hash, then reapplies the
# original attributes and timestamps captured before modification.
# Returns $true if the file contents were restored and verified.
function Restore-Shortcut {
    param([System.IO.FileInfo]$File, [string]$BackupPath, $Meta)
    $script:LastRestoreError = ''
    try {
        Copy-Item -LiteralPath $BackupPath -Destination $File.FullName -Force -ErrorAction Stop
        $h1 = Get-FileHashHex -LiteralPath $File.FullName
        $h2 = Get-FileHashHex -LiteralPath $BackupPath
        if ($h1 -ne $h2) {
            $script:LastRestoreError = 'Restored file did not match the backup (SHA-256 mismatch)'
            return $false
        }
    }
    catch {
        $script:LastRestoreError = $_.Exception.Message
        Write-Host "       Restore error: $($_.Exception.Message)"
        return $false
    }

    try {
        Set-FileMetadata -Path $File.FullName -Meta $Meta
    }
    catch {
        Write-WarningLog "Contents restored, but original timestamps/attributes could not be fully reapplied: $($_.Exception.Message)"
    }
    return $true
}

# ---------------- PROMPTS ----------------

function Read-PathPrefix {
    param([string]$Prompt, [string]$Default)
    while ($true) {
        $answer = Read-Host "$Prompt [$Default]"
        if ([string]::IsNullOrWhiteSpace($answer)) { $answer = $Default }
        $answer = $answer.Trim().Trim('"')
        if ($answer -match '^([A-Za-z]):?\\?$') {
            return ($Matches[1].ToUpper() + ':\')
        }
        if ($answer -match '^([A-Za-z]:\\|\\\\[^\\]+\\[^\\]+)') {
            return ($answer.TrimEnd('\') + '\')
        }
        Write-ErrorLog "Enter a drive letter (P or P:) or a full path (C:\folder\sub or \\server\share\sub)"
    }
}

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
Write-Host "       SHORTCUT PATH REMAPPER v1.4.2"
Write-Host "========================================"
Write-Host ""

Write-Host "Press Enter at a prompt to accept the default shown in [brackets]."
Write-Host ""

$Root      = Read-RootPath   "Search location"                                                  $DefaultRoot
$OldPrefix = Read-PathPrefix "Old drive or path (shortcuts pointing here will be changed)"      $DefaultOld
$NewPrefix = Read-PathPrefix "New drive or path"                                                $DefaultNew

$OldBare = $OldPrefix.TrimEnd('\')
$NewBare = $NewPrefix.TrimEnd('\')

Write-Host ""
Write-Info "Search location: $Root"
Write-Info "Old path:        $OldPrefix"
Write-Info "New path:        $NewPrefix"
Write-Info "Dry run:         $DryRun"
Write-Info "Remap:           Target=$RemapTarget WorkingDir=$RemapWorkingDirectory Icon=$RemapIcon"
Write-Info "Output folder:   $OutDir"
Write-Host ""

if (-not (Test-Path -LiteralPath $Root -PathType Container)) {
    Write-ErrorLog "Search location does not exist: $Root"
    exit 1
}

if ($OldPrefix -notmatch '^([A-Za-z]:\\|\\\\)' -or
    $NewPrefix -notmatch '^([A-Za-z]:\\|\\\\)') {
    Write-ErrorLog "Invalid path configuration."
    exit 1
}

if ($OldPrefix -ieq $NewPrefix) {
    Write-ErrorLog "Old and new paths are identical."
    exit 1
}

if (-not ($RemapTarget -or $RemapWorkingDirectory -or $RemapIcon)) {
    Write-ErrorLog "Nothing to remap: all property toggles are off."
    exit 1
}

if ($DryRun) {
    Write-WarningLog "DRY RUN ENABLED - No shortcuts will be modified."
}

# Output folder and incremental CSV logs
try {
    New-Item -ItemType Directory -Path $OutDir -Force -ErrorAction Stop | Out-Null
    $utf8 = New-Object System.Text.UTF8Encoding($true)

    $script:LogWriter = New-Object System.IO.StreamWriter($LogPath, $false, $utf8)
    $script:LogWriter.AutoFlush = $true
    $script:LogWriter.WriteLine('"Timestamp","Shortcut","Property","OldValue","NewValue","Status","BackupFile","Metadata"')

    $script:ManifestWriter = New-Object System.IO.StreamWriter($ManifestPath, $false, $utf8)
    $script:ManifestWriter.AutoFlush = $true
    $script:ManifestWriter.WriteLine('"Timestamp","OriginalPath","BackupFile","Sha256","Attributes","CreatedUtc","WrittenUtc","AccessedUtc"')
}
catch {
    Write-ErrorLog "Could not create output folder or logs: $OutDir"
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
    foreach ($w in @($script:LogWriter, $script:ManifestWriter)) {
        if ($null -ne $w) { try { $w.Dispose() } catch { } }
    }
    exit 1
}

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

    foreach ($err in @($ScanErrs)) {
        $script:ScanErrors++
        $target = if ($err.TargetObject) { [string]$err.TargetObject } else { '(unknown)' }
        [void](Add-LogRow $target 'ScanError' '' '' $err.Exception.Message)
        Add-ErrorEntry 'SCAN ERROR' $target $err.Exception.Message
        Write-ErrorLog "Could not access: $target"
    }

    Write-Info "Found $($Files.Count) shortcut(s). Scan errors: $($script:ScanErrors)"
    Write-Host ""

    foreach ($File in $Files) {
        $script:Scanned++
        Write-Host "[$($script:Scanned)] $($File.FullName)"

        $Shortcut = $null
        $Verify   = $null

        try {
            $Shortcut = $Shell.CreateShortcut($File.FullName)
            $Changes  = @()

            if ($RemapTarget) {
                $old = $Shortcut.TargetPath
                $new = Convert-DrivePath $old
                if ($null -ne $new) { $Changes += [pscustomobject]@{ Property = 'TargetPath'; Old = $old; New = $new } }
            }
            if ($RemapWorkingDirectory) {
                $old = $Shortcut.WorkingDirectory
                $new = Convert-DrivePath $old
                if ($null -ne $new) { $Changes += [pscustomobject]@{ Property = 'WorkingDirectory'; Old = $old; New = $new } }
            }
            if ($RemapIcon) {
                $old = $Shortcut.IconLocation
                $new = Convert-IconLocation $old
                if ($null -ne $new) { $Changes += [pscustomobject]@{ Property = 'IconLocation'; Old = $old; New = $new } }
            }

            if ($Changes.Count -eq 0) {
                if ([string]::IsNullOrWhiteSpace($Shortcut.TargetPath) -and
                    [string]::IsNullOrWhiteSpace($Shortcut.WorkingDirectory) -and
                    [string]::IsNullOrWhiteSpace($Shortcut.IconLocation)) {
                    $script:Skipped++
                    [void](Add-LogRow $File.FullName '-' '' '' 'Skipped (empty/unsupported)')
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
                foreach ($c in $Changes) { [void](Add-LogRow $File.FullName $c.Property $c.Old $c.New 'DryRun') }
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
            $MetaSummary = Get-MetadataFields $Meta
            $BackupInfo  = Backup-Shortcut -File $File -Meta $Meta

            if ($null -eq $BackupInfo) {
                $script:Failed++
                $attemptedName = if ($script:LastBackupPath) { [System.IO.Path]::GetFileName($script:LastBackupPath) } else { '' }
                foreach ($c in $Changes) {
                    [void](Add-LogRow $File.FullName $c.Property $c.Old $c.New "BackupFailed - shortcut NOT modified ($($script:LastBackupError))" $attemptedName $MetaSummary)
                }
                Add-ErrorEntry 'BACKUP FAILED (shortcut not modified)' $File.FullName "$($script:LastBackupError); attempted backup: $($script:LastBackupPath)"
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
                $Problem = "Save/verification error: $($_.Exception.Message)"
            }

            if ($null -eq $Problem) {
                $script:Updated++

                # Release the verify handle, then put the original attributes/timestamps back
                Release-ComObject $Verify
                $Verify = $null
                $Status = 'Updated'
                try {
                    Set-FileMetadata -Path $File.FullName -Meta $Meta
                }
                catch {
                    $Status = "Updated (timestamps/attributes not reapplied: $($_.Exception.Message))"
                    Write-WarningLog "Updated, but original timestamps/attributes could not be reapplied: $($_.Exception.Message)"
                }

                foreach ($c in $Changes) {
                    [void](Add-LogRow $File.FullName $c.Property $c.Old $c.New $Status $BackupInfo.Name $MetaSummary)
                }
                Write-Success "Shortcut successfully updated."
                Write-Host ""
                continue
            }

            # --- Save or verification failed: restore the original from backup ---
            $script:Failed++
            Write-ErrorLog $Problem
            Add-ErrorEntry 'SAVE/VERIFY FAILED' $File.FullName $Problem
            Write-Info "Restoring original shortcut from backup..."

            if (Restore-Shortcut -File $File -BackupPath $BackupInfo.Path -Meta $Meta) {
                $script:RolledBack++
                Add-ErrorEntry 'ROLLED BACK (original restored)' $File.FullName $Problem
                foreach ($c in $Changes) {
                    [void](Add-LogRow $File.FullName $c.Property $c.Old $c.New "RolledBack ($Problem)" $BackupInfo.Name $MetaSummary)
                }
                Write-WarningLog "Original shortcut restored."
            }
            else {
                $script:RollbackFailed++
                Add-ErrorEntry 'ROLLBACK FAILED (restore manually)' $File.FullName "Backup: $($BackupInfo.Path). Restore error: $($script:LastRestoreError). Original problem: $Problem"
                foreach ($c in $Changes) {
                    [void](Add-LogRow $File.FullName $c.Property $c.Old $c.New "ROLLBACK FAILED - restore manually ($Problem)" $BackupInfo.Name $MetaSummary)
                }
                Write-ErrorLog "ROLLBACK FAILED. Restore manually from: $($BackupInfo.Path)"
            }
            Write-Host ""
        }
        catch {
            $script:Failed++
            $message = $_.Exception.Message
            [void](Add-LogRow $File.FullName '-' '' '' "ProcessingError: $message")
            Add-ErrorEntry 'PROCESSING ERROR' $File.FullName $message
            Write-ErrorLog "Could not process shortcut."
            Write-Host "       $message"
            Write-Host ""
        }
        finally {
            Release-ComObject $Verify
            Release-ComObject $Shortcut
        }
    }
}
catch {
    $message = $_.Exception.Message
    Write-ErrorLog "Unexpected error during scan: $message"
    [void](Add-LogRow '-' 'FatalError' '' '' $message)
    Add-ErrorEntry 'FATAL ERROR' '-' $message
}
finally {
    Release-ComObject $Shell

    $writerChecks = @(
        @{ Writer = $script:LogWriter;      Flag = 'Log' }
        @{ Writer = $script:ManifestWriter; Flag = 'Manifest' }
        @{ Writer = $script:ErrWriter;      Flag = 'ErrorLog' }
    )
    foreach ($entry in $writerChecks) {
        $w = $entry.Writer
        if ($null -ne $w) {
            try {
                $w.Flush()
                $w.Dispose()
            }
            catch {
                $errMsg = $_.Exception.Message
                Write-ErrorLog "Could not close $($entry.Flag) cleanly: $errMsg"
                switch ($entry.Flag) {
                    'Log'      { $script:LogWriteFailed = $true;      $script:LogWriteError      = $errMsg }
                    'Manifest' { $script:ManifestWriteFailed = $true; $script:ManifestWriteError = $errMsg }
                    'ErrorLog' { $script:ErrorLogWriteFailed = $true; $script:ErrorLogWriteError = $errMsg }
                }
            }
        }
    }
}

# ---------------- SUMMARY ----------------

$Elapsed     = (Get-Date) - $StartTime
$ElapsedText = '{0:D2}:{1:D2}:{2:D2}' -f [int][Math]::Floor($Elapsed.TotalHours), $Elapsed.Minutes, $Elapsed.Seconds

Write-Host ""
Write-Host "========================================"
Write-Host "             FINAL SUMMARY"
Write-Host "========================================"

Write-Host "Search location:      $Root"
Write-Host "Path replacement:     $OldPrefix -> $NewPrefix"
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
Write-Host "Backup manifest:      $ManifestPath"
if ($script:ErrorEntries -gt 0) {
    Write-Host "Error log:            $ErrorPath ($($script:ErrorEntries) entries)" -ForegroundColor Red
}
if (-not $DryRun -and ($script:Updated + $script:Failed) -gt 0) {
    Write-Host "Backups:              $BackupDir"
}
Write-Host "Elapsed time:         $ElapsedText"
Write-Host "========================================"

if ($script:LogWriteFailed)      { Write-ErrorLog "CSV logging encountered an error: $script:LogWriteError" }
if ($script:ManifestWriteFailed) { Write-ErrorLog "Backup manifest encountered an error: $script:ManifestWriteError" }
if ($script:ErrorLogWriteFailed) { Write-ErrorLog "Error logging encountered an error: $script:ErrorLogWriteError" }
if ($script:ScanErrors -gt 0) {
    Write-WarningLog "Some folders could not be scanned; shortcuts inside them were NOT processed. See the CSV log."
}
if ($script:RollbackFailed -gt 0) {
    Write-ErrorLog "One or more shortcuts could not be restored automatically. Use backup-manifest.csv for recovery."
}
if ($DryRun) {
    Write-WarningLog "Dry run completed. No shortcuts were modified."
    Write-WarningLog 'Set $DryRun = $false to apply the changes.'
}

Write-Host ""

if ($script:RollbackFailed -gt 0) { exit 2 }
elseif ($script:Failed -gt 0 -or $script:ScanErrors -gt 0 -or
        $script:LogWriteFailed -or $script:ManifestWriteFailed -or $script:ErrorLogWriteFailed) { exit 1 }
else { exit 0 }