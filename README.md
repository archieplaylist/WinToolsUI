# WinToolsUI

A portable, single-file PowerShell WPF utility for Windows 10 and 11 system setup, package management, optimization, and maintenance.

## Features

- **Discover / Install**: Search Winget and Chocolatey repositories, pick from Quick Templates, manage an install queue (with JSON export/import), and install silently with optional System Restore Point creation.
- **Installed & Updates**: View and filter Desktop/External apps and Windows/Store apps, update selected or all apps, uninstall with an opt-in heuristic leftover cleaner, and fall back natively to Registry/Appx if Winget is unavailable.
- **Optimize**: Data-driven Customization (theme, taskbar, Start Menu, File Explorer), Privacy & Ads (including Minimal/Standard/Maximal templates), and Gaming/Performance registry tweaks.
- **Utilities**: SFC & DISM repair, Windows Update reset, Restore Points, Win32 Long Paths, Network reset, SMBv1 & File/Printer Sharing toggles, Hibernate & Fast Startup toggles, Winget/Store repair, Chocolatey installer, Disk/Event Log/Icon Cache cleanup, Driver updates (Windows Update & SDIO), and ODBC DSN backup/restore.
- **Backup & Restore**: Full Windows manual backup, restore, and verification ported from [winBackup](https://github.com/archieplaylist/winBackup) with granular category & sub-item selection (Known Folders, Dotfiles, detected AppData folders across `Roaming`/`Local`/`LocalLow`, detected Browsers, Generic Windows Credentials, Wi-Fi Profiles, and Installed Apps), optional custom exclusions, native AES-256-CBC + HMAC-SHA256 encryption for sensitive data, Dry-Run previews, conflict policies (`BackupBeforeOverwrite`, `SkipExisting`, `Overwrite`), configurable parallel workers (`1`/`2`/`3`), and direct loading of backed-up `winget-apps.json` into the Install Queue.
- **Parallel & Multi-Threaded Engine**: Powered by a native PowerShell 5.1 `RunspacePool` with conflict-group locking so independent tasks (such as Backup, Search, Installed refresh, and Verify) run concurrently with an **Active Background Tasks** bar and per-task Stop controls, plus intra-task parallelism for Winget + Chocolatey Search/Installed scans and Backup/Restore categories.

## Requirements

- Windows 10 or Windows 11
- Windows PowerShell 5.1 (built-in)
- Administrator privileges are requested on launch (falls back cleanly to Standard User mode with restricted system tools if declined)

## How to Use

- Double-click [run.bat](run.bat) to launch without a visible console window.

### Unblock Downloaded Files

If Windows blocks the script after downloading from the internet:

1. Right-click `WinToolsUI.ps1` in File Explorer and select **Properties**.
2. On the **General** tab under **Security**, check **Unblock** and click **Apply**.
