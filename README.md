# Shortcut Path Remapper

A PowerShell script that recursively finds Windows shortcut (`.lnk`) files and rewrites paths that start with one prefix so they start with another. Use it when a drive letter changes, a share moves, or a folder is relocated and you need hundreds of shortcuts to follow.

A prefix can be a whole drive or a full folder path:

| Old | New |
| --- | --- |
| `X:\` | `P:\` |
| `C:\Users\<users>\Documents\Archive\` | `P:\test\` |
| `\\oldserver\share\` | `\\newserver\share\` |

**Version:** 1.4.2

## Features

- **Dry run by default.** Nothing is modified until you set `$DryRun = $false`.
- **Verified backups.** Before a shortcut is changed, it is copied and the copy is checked by SHA-256 hash. If the backup fails, the shortcut is left untouched.
- **Automatic rollback.** If saving or verification fails, the original is restored from the backup, hash-verified, and its attributes and timestamps are reapplied.
- **Timestamps preserved.** After a successful update, the original attributes and timestamps are reapplied so "Date modified" doesn't change.
- **Crash-resistant logging.** The CSV log and backup manifest are flushed after every row, so they survive an interrupted run.
- **Nothing silently skipped.** Folders that can't be scanned are logged and reported.
- **Whole-folder matching.** `C:\foo\` matches `C:\foo\bar.exe` but not `C:\foobar\bar.exe`. Matching is case-insensitive.

## Requirements

- Windows
- PowerShell 5.1 or later (the script uses the `WScript.Shell` COM object to read and write shortcuts)
- Read/write access to the shortcuts you want to change

## Usage

1. Download `Remap-Shortcuts.ps1`.
2. Open PowerShell and run it. If your execution policy blocks it:

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\Remap-Shortcuts.ps1
   ```

3. Answer the three prompts. Press **Enter** to accept the default shown in brackets.

   ```
   Search location [D:\]:
   Old drive or path (shortcuts pointing here will be changed) [X:]:
   New drive or path [P:]:
   ```

   Drive letters can be typed as `P`, `P:`, or `P:\`. Full local and UNC paths are also accepted.

4. Review the dry-run output and the `changes.csv` it produces.
5. Open the script, set `$DryRun = $false`, and run it again to apply the changes.

**Recommended:** the first time you use a real run, copy a few shortcuts into a test folder and run it against that folder first.

## Configuration

Edit the variables at the top of the script.

| Variable | Default | Description |
| --- | --- | --- |
| `$DefaultRoot` | `D:\` | Default search location offered at the prompt |
| `$DefaultOld` | `X:` | Default old drive or path |
| `$DefaultNew` | `P:` | Default new drive or path |
| `$DryRun` | `$true` | Preview only. Set to `$false` to modify shortcuts |
| `$RemapTarget` | `$true` | Remap the shortcut's target path |
| `$RemapWorkingDirectory` | `$true` | Remap the "Start in" folder |
| `$RemapIcon` | `$false` | Remap the icon location (the icon index is preserved) |
| `$OutputBase` | `%USERPROFILE%\ShortcutRemap` | Where logs and backups are written |

The `$OutputBase` folder is excluded from scans, so backups are never processed as shortcuts.

## What is and isn't changed

- **Changed:** `TargetPath`, `WorkingDirectory`, and optionally `IconLocation`.
- **Never changed:** arguments, hotkeys, window style, and description. If a shortcut's arguments contain the old path, you'll need to update those separately.

## Output

Each run creates a timestamped folder, for example `%USERPROFILE%\ShortcutRemap\20261130-141500\`:

| File | Contents |
| --- | --- |
| `changes.csv` | One row per property change, scan error, or failure, with the status and backup file name |
| `backup-manifest.csv` | Maps each backed-up shortcut to its backup file, SHA-256 hash, attributes, and timestamps |
| `errors.txt` | One line per problem. Created only if something fails |
| `backup\` | Flat, sequentially named copies (`000001.lnk`, `000002.lnk`, ...) |

## Restoring from a backup

If you need to undo a change manually:

1. Open `backup-manifest.csv` and find the row for the shortcut by its `OriginalPath`.
2. Copy the matching file from the `backup\` folder (the `BackupFile` column) over the original path.
3. Optionally verify it against the `Sha256` column.

## Exit codes

| Code | Meaning |
| --- | --- |
| `0` | Clean run |
| `1` | One or more shortcuts failed, or some folders could not be scanned |
| `2` | A rollback failed. A shortcut may need manual restoration from backup |

This makes the script usable from scheduled tasks or other automation.

## Known limitations

- **Re-saving can drop data.** Shortcuts are rewritten through the `WScript.Shell` interface, which can lose properties it doesn't expose (such as AppUserModelID or tracker data). Spot-check a few shortcuts after a real run. The verified backups let you revert.
- **Path normalization.** If Windows normalizes a path differently on save, verification can report a false failure. The shortcut is rolled back safely and you can re-run.
- **Long paths.** Folders or files beyond the 260-character path limit are reported as scan errors rather than processed.
- **Special shortcuts.** Shortcuts with no target path (such as some shell objects) are skipped and logged.
- **Unscanned folders.** Folders you can't access are listed in the log and in the summary. Shortcuts inside them are not processed.

## License

Add your license here (for example, MIT).