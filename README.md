[README.txt](https://github.com/user-attachments/files/36135429/README.txt)
TwinSweep v1.2.0 - Duplicate File & Folder Finder
==================================================

A Windows PowerShell + WinForms tool that finds duplicate files and duplicate
folders, lets you tick the copies you do not want, and then quarantine, recycle,
or permanently delete them. Everything runs per-user; no administrator rights.

FILES IN THIS PACKAGE
---------------------
TwinSweep.ps1                                  Main GUI application (v1.2.0)
TwinSweep.ico                                  App icon (form title bar + shortcut)
TwinSweep.vbs                                  Double-click launcher (hides the console)
Install-DuplicateMenu.ps1                      One-click installer: context menu + desktop shortcut
Uninstall-DuplicateMenu.ps1                    Removes context menu + shortcut
Add-DuplicateSearch-ContextMenu.reg           Registry import alternative (context menu)
Remove-DuplicateSearch-ContextMenu.reg         Registry import alternative (remove menu)
README.txt                                     This file

QUICK START (RUN THE APP)
-------------------------
Option A: double-click TwinSweep.vbs (no console window).
Option B: right-click TwinSweep.ps1 > "Run with PowerShell".
Option C (command line):
    powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\TwinSweep.ps1

If Windows blocks the script, use the -ExecutionPolicy Bypass flag above;
do not set the machine-wide policy to Unrestricted.

GUI FEATURES
------------
Modes:
  - Files   : compare individual files
  - Folders : compare whole folders by their contents (name list + hashes)

Presets (Files mode):
  - Standard (Size + SHA256)  : quick size match, partial-hash filter, full SHA-256 confirm
  - Quick (Name + Size)       : fast name + size match
  - Thorough (Full SHA256)    : full hash of every file, slowest but exact
  - Name Only (Loose)         : same file name, any size

Other options:
  - Include subfolders / Min size (KB) / Extension filter (e.g. jpg,png)
  - Auto-tick duplicates after scan (keeps the newest item per group)
  - Tick All Duplicates Only, Keep Newest / Oldest / Shortest Path, Invert, Untick
  - Move ticked items to quarantine (Desktop\TwinSweep_Quarantine), Recycle Bin,
    or permanent delete; Open Location; Copy Paths; Export Report (CSV)

Theme settings:
  - Theme dropdown (Light / Dark) in Scan options; the choice is saved to
    %LOCALAPPDATA%\TwinSweep\settings.json and restored on next launch.

INSTALL THE WINDOWS CONTEXT MENU (RIGHT-CLICK SEARCH)
-----------------------------------------------------
Easiest: open TwinSweep and click "Install Context Menu".
This copies TwinSweep.ps1 (+ TwinSweep.ico) to %LOCALAPPDATA%\Programs\TwinSweep,
adds a "Search for duplicates" verb to files, folders, and folder backgrounds,
and creates Desktop\TwinSweep.lnk with the app icon.

Or run the installer script:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Install-DuplicateMenu.ps1

Registry alternative: double-click Add-DuplicateSearch-ContextMenu.reg
(use this only after Install-DuplicateMenu.ps1 has copied the script, because
the menu command launches the copy under %LOCALAPPDATA%\Programs\TwinSweep).

REMOVE
------
In the GUI click "Remove Context Menu", or run:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Uninstall-DuplicateMenu.ps1
Add -RemoveScriptFolder to also delete %LOCALAPPDATA%\Programs\TwinSweep.
Or double-click Remove-DuplicateSearch-ContextMenu.reg.

SAFETY NOTES
------------
- Nothing is deleted until you choose an action after ticking items.
- Quarantine moves files to a folder on the Desktop instead of deleting.
- Recycle Bin sends items to the Recycle Bin (recoverable); permanent delete
  cannot be undone.
- The context menu uses HKCU (current user only); uninstall cleans all keys.

VERSION HISTORY
---------------
1.2.0  In-GUI Install/Remove Context Menu buttons; Light/Dark theme with
       persisted settings; app icon + desktop shortcut; file argument opens
       its parent folder; version bump.
1.1.0  GUI duplicate finder with files/folders modes, presets, ticking,
       quarantine/recycle/delete, CSV export.
