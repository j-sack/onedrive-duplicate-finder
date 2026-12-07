# OneDrive Duplicate Finder

Find duplicate files and duplicate photos in your **personal OneDrive**, directly online, without downloading everything. You pick the folders to check in a simple window, then clean up safely in your browser.

- **Exact duplicates**: files with exactly the same content, even if the name differs.
- **Visually similar photos**: resized, re-saved or rotated versions of the same photo.
- **Safe**: nothing is deleted permanently. Files go to the OneDrive recycle bin (restorable for 30 days), and at least one file per group always stays.

Works on Windows 11. Only small thumbnails are downloaded; your photos stay in the cloud.

## Quick start: the .exe (no Python needed)

1. Go to **Releases** (right side of the GitHub page) and download **OneDriveDuplicateFinder.exe**.
2. Install **rclone** once (handles the secure Microsoft sign-in): right-click Start > **Terminal** and type `winget install Rclone.Rclone`. Alternatively, put `rclone.exe` from [rclone.org](https://rclone.org/downloads/) next to the .exe.
3. Double-click **OneDriveDuplicateFinder.exe**. It opens straight in the folder picker; continue at step 2 of [Usage](#usage).

Windows may show "Windows protected your PC" because the .exe is not code-signed. Click **More info** > **Run anyway**. If you prefer not to, use the Python version below: it does exactly the same.

## Installation of the Python version (one time)

1. **Download this tool.** On GitHub, click the green **Code** button > **Download ZIP**. Extract the ZIP to a folder, for example `Documents\OneDrive Duplicate Finder`.
2. **Install Python.** Right-click Start > **Terminal** and type:
   ```
   winget install Python.Python.3.12
   ```
3. **Install rclone** (free; handles the secure Microsoft sign-in). In the same Terminal, type:
   ```
   winget install Rclone.Rclone
   ```
4. Close the Terminal. Everything else is done by double-clicking.

## Usage

1. Double-click **`Pick OneDrive folders.bat`**.
   The first time, it automatically installs the required Python packages (Pillow, pillow-heif, send2trash).
2. **First sign-in:** a Microsoft browser window opens. Sign in with your Microsoft account and click **Accept**. The tool then continues by itself. You only need to do this once.
3. **Pick folders:** a window shows the folders in your OneDrive.
   - Click a folder to tick (☑) or untick (☐) it.
   - Click the arrow in front of a folder to show its subfolders. You can also tick just a subfolder.
   - A ticked folder is scanned including all its subfolders.
   - Click **Find duplicates**.
4. The black window shows the progress. With tens of thousands of photos the first scan can take a while; a second scan is much faster.
5. Your browser then opens with the results:
   - Tabs **Exact duplicates** and **Visually similar photos**.
   - Tick what can go, or click **Keep only this one** on the copy you want to keep.
   - **Auto-select** ticks everything in each group except the best copy (highest resolution, then largest file, then oldest). Nothing is deleted yet.
   - **Move to Recycle Bin** deletes the ticked files only after you confirm.
6. Keep the black window open while you work. Closing it ends the tool.

## Other ways to start

| File / command | What it does |
|---|---|
| `Pick OneDrive folders.bat` | Online, with folder picker (recommended). |
| `Start.bat` | Local mode: scans the OneDrive folder on your PC. Online-only files (cloud icon) are skipped. |
| `py onedrive_duplicates.py --online "Pictures"` | Online, directly in one folder, without the picker. |
| `py onedrive_duplicates.py "D:\Photos"` | Local, in any folder. |

Extra options (add them after the command, or after `--pick` in a `.bat` file):

| Option | Meaning |
|---|---|
| `--pick` | Pick online folders in a window. |
| `--sensitivity 4` | 0-12: how different "visually similar" photos may be. Higher finds more, but also more false matches. |
| `--no-photos` | Only exact duplicates (faster). |
| `--min-kb 100` | Ignore files smaller than 100 KB. |
| `--remote name` | Use another rclone remote (if you have several). |
| `--include-cloud` | Local mode: include online-only files (they will be downloaded). |

## Building the .exe yourself

Double-click **`build-exe.bat`** (Python required). The result is `dist\OneDriveDuplicateFinder.exe`. The .exe is not faster than the Python version; it just saves users from installing Python.

## Troubleshooting

- **"Python was not found"**: install Python (step 2), then restart your PC if needed.
- **"Online mode needs rclone"**: install rclone (step 3) and close all Terminal windows.
- **Login expired**: the tool notices this and opens the Microsoft sign-in again.
- **Reset the sign-in**: open Terminal and type `rclone config delete onedrive`, then start the tool again.
- **Error when deleting**: the page shows Microsoft's error message. If the file is open in another program or is being synced, close it and try again.

## Privacy

- The tool only talks to Microsoft (Graph API) using your own login. Nothing is sent to third parties.
- The results page runs only on your own PC (`127.0.0.1`).
- rclone stores the login in your own Windows profile (`%APPDATA%\rclone`), not in this folder, so it never ends up on GitHub.
- Cached scan results are stored in `%LOCALAPPDATA%\OneDriveDuplicates`.

## License

MIT, see [LICENSE](LICENSE).
