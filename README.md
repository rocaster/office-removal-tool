# Office Removal Tool

Forced, complete removal of Microsoft Office from Windows 10 and Windows 11, for the cases where the normal uninstall, Microsoft's own tools and third-party uninstallers all fail.

After it runs, a fresh Office install no longer reports that "another version is already installed".

Covers MSI and Click-to-Run installs, Office 2007 through 2024 and Microsoft 365 Apps, on x64, x86 and ARM64. It does not download anything (the Microsoft SaRA command-line tool was removed from Windows in 2026).

## Files

| File | Purpose |
| --- | --- |
| `Remove-Office.bat` | Launcher. Asks for Administrator rights and runs the script in 64-bit Windows PowerShell with `-ExecutionPolicy Bypass`. |
| `Remove-OfficeCompletely.ps1` | The removal script. |

## Usage

1. Copy both files to the same folder on the target PC.
2. Dry run first, which lists everything that would be removed without changing anything:
   ```
   Remove-Office.bat -WhatIf
   ```
3. Run it for real by double-clicking `Remove-Office.bat`.
4. Reboot before installing Office again.

The log is written to `C:\OfficeRemovalLogs`.

### Parameters

| Parameter | Effect |
| --- | --- |
| `-WhatIf` | Dry run. Nothing is changed. |
| `-SkipUninstall` | Skips the normal uninstall attempts and goes straight to the forced cleanup. |
| `-RemoveOutlookData` | Also deletes `%LOCALAPPDATA%\Microsoft\Outlook` (OST/PST caches). Back up PST files first. |
| `-NoReboot` | Does not offer to reboot at the end. |

## What it does

1. Stops Office processes and services (`ClickToRunSvc`, `osppsvc`, `ose`).
2. Removes Office product keys and licenses from the Windows licensing service.
3. Tries a normal uninstall first: Click-to-Run (`productstoremove=AllProducts`) and `msiexec /x` for every MSI product.
4. Removes Office Microsoft Store (AppX) packages, installed and provisioned.
5. Deletes Office services and scheduled tasks.
6. Deletes Office folders: Program Files, Common Files, ProgramData, MSOCache, and per-user caches, licenses and shortcuts for every profile.
7. Cleans Windows Installer registrations for Office (product codes ending in `0000000FF1CE`, compressed form `F01FEC`) in Products, Features, Patches, UpgradeCodes and Components.
8. Cleans Office registry keys in HKLM, WOW6432Node and every user hive, including the Default profile (offline hives are loaded temporarily).
9. Schedules any locked file for deletion at the next reboot.

## Notes

- Must run as Administrator, in 64-bit PowerShell (the launcher handles both).
- User documents are not touched. Outlook PST/OST files are kept unless `-RemoveOutlookData` is used.
- The Microsoft sign-in cache (`OneAuth`, `IdentityCache`) is cleared, so Teams and OneDrive may ask users to sign in again.
- This is a forced removal tool. Use it at your own risk.

## License

[MIT](LICENSE)
