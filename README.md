# Turkish Character Renamer

A PowerShell script that renames files and folders so that Turkish letters become plain ASCII equivalents. It shows a preview and asks for confirmation before changing anything.

## Features

- Renames files and folders in all subfolders, including hidden items
- Converts Turkish letters to ASCII
- Changes all-uppercase names to first letter uppercase, the rest lowercase
- Previews every change before applying it
- Skips a rename if the new name already exists, so nothing is overwritten
- Neither follows nor renames symbolic links and junctions
- Leaves the selected root folder's name unchanged

## Character conversions

| Turkish | ASCII |
|---------|-------|
| ç Ç | c C |
| ğ Ğ | g G |
| ı İ | i I |
| ö Ö | o O |
| ş Ş | s S |
| ü Ü | u U |

## Examples

| Before | After |
|--------|-------|
| `AŞI.TXT` | `Asi.txt` |
| `Öğrenci Listesi.xlsx` | `Ogrenci Listesi.xlsx` |
| `ÇALIŞMALAR` | `Calismalar` |
| `README.TXT` | `Readme.txt` |

The uppercase rule applies to **any** all-uppercase name, including names with no Turkish letters. The extension counts as part of the name, so `photo.JPG` is left unchanged while `PHOTO.JPG` becomes `Photo.jpg`.

## Requirements

- Windows
- Windows PowerShell 5.1 or PowerShell 7+
- Permission to rename items in the target folder

## Usage

### Option 1: Right-click

1. Right-click `Turkish-Character-Renamer.ps1` and choose **Run with PowerShell**.
2. Enter the folder path, or press Enter to use the current folder.
3. Review the preview.
4. Type `YES` (in capitals) to proceed. Anything else cancels.

### Option 2: Command line

```powershell
.\Turkish-Character-Renamer.ps1 -Path "D:\My Documents"
```

## If the script is blocked

PowerShell's execution policy may stop downloaded scripts from running. To allow it for a single run:

```powershell
powershell -ExecutionPolicy Bypass -File .\Turkish-Character-Renamer.ps1
```

Review any script before running it this way.

## Warnings

- **There is no undo.** Back up important folders, or try the script on a copy first.
- Renaming can break shortcuts, playlists, document links and program references that use the old names.
- Be careful with folders synced by OneDrive, Dropbox or similar services, because renames sync to other devices.
- Do not run it on system or program folders.
