# Turkish Character Renamer

A PowerShell script that renames files and folders so their names use US/ASCII letters instead of Turkish ones. Every run is written to an Excel log, and the log can be used to undo the changes.

## What it changes

| Turkish | US/ASCII |
|---|---|
| ç Ç | c C |
| ğ Ğ | g G |
| ı İ | i I |
| ö Ö | o O |
| ş Ş | s S |
| ü Ü | u U |

Names that are entirely uppercase are also changed to first letter uppercase and the rest lowercase, for example `README.TXT` becomes `Readme.txt`.

Notes:

- The selected root folder itself is not renamed.
- Files and folders inside it are renamed, including sub-folders.
- Symbolic links and junctions are skipped.
- If the new name already exists, the item is skipped and shown as skipped in the log.

## Requirements

- Windows with PowerShell 5.1 or later.
- Excel is not needed to run the script. It is only needed to open the log.

## Usage

1. Right-click `Turkish-Character-Renamer.ps1` and choose **Run with PowerShell**, or run it from PowerShell:

   ```powershell
   .\Turkish-Character-Renamer.ps1
   .\Turkish-Character-Renamer.ps1 -Path "D:\My Documents"
   ```

2. Enter the folder path, or press Enter to use the current folder. A path copied with "Copy as path" in Explorer works.
3. Choose from the menu:

   ```
   1. Rename files and folders
   2. Revert (undo) using the log file
   3. Exit
   ```

If the script is blocked by the execution policy, run it with:

```powershell
powershell -ExecutionPolicy Bypass -File .\Turkish-Character-Renamer.ps1
```

## Rename (option 1)

1. The script asks **who is doing this update**. The name is saved in the log.
2. It scans the folder and saves the log in the root of the folder as a preview. Nothing has been changed yet. The file opens so you can read it.
3. It asks **Do you have a backup of this folder?** If you answer no, it stops and changes nothing.
4. It asks **Did you review the Excel file?** If you answer no, it stops and changes nothing.
5. It renames the items and updates the log.
6. It says that your files are updated and asks you to check them, then asks whether you want to revert. Answer yes to undo the changes straight away.

## Revert (option 2)

1. The script looks for log files in the root of the selected folder.
2. If there is none, it shows a message that it needs the log file to revert.
3. If there is one, it picks the latest rename log that has not been reverted yet, shows who did it and when, and asks you to confirm.
4. It reads the new name and the original name from the log and puts the original names back. Parent folders are restored before the items inside them.
5. It saves a new log for the revert.

If you renamed more than once, option 2 undoes the latest run first. Choose it again to undo the one before.

## Log file

- One log per run, saved in the root of the folder: `Renamed_YYMMDD-HHMMSS.xlsx`.
- The top of the sheet shows the action (Rename or Revert), who did it, the date and time, the folder and the result.
- Below that is one list for files and folders with three columns:

| Renamed | Original name | New name |
|---|---|---|
| RENAMED | Z:\test\Turkish_Test_Data\ctZYğöBJl\HİguVhyshFvJP.txt | HIguVhyshFvJP.txt |
| RENAMED | Z:\test\Turkish_Test_Data\ctZYğöBJl | ctZYgoBJl |

- The first column shows what happened to each item, such as `RENAMED`, `SKIPPED` or `FAILED`.
- The log is saved before the renaming starts, so a revert still works if a run is interrupted.
- Keep the log files in the folder. Revert needs them, and the script does not rename them.
- Close the log in Excel before running a revert or a new rename, or the script cannot save it.

## Recommended before first use

- Make a backup of the folder.
- Try the script on a copy of your folder: rename, check the result, revert, and check that the names match the originals.
- Or create test data with the generator below and try the renamer on that.

---

# Turkish File & Folder Generator

A second PowerShell script, `Turkish_File_Generator.ps1`, that creates a test directory structure using Turkish characters in folder and file names. Use it to try the renamer safely.

## Features

- Prompts for the number of folders to create.
- Prompts for the number of empty `.txt` files per folder.
- Displays a summary and asks for confirmation before creating anything.
- Generates names using the Turkish alphabet, including uppercase and lowercase characters:
  - Uppercase: `ABCÇDEFGĞHIİJKLMNOÖPRSŞTUÜVYZ`
  - Lowercase: `abcçdefgğhıijklmnoöprsştuüvyz`
- Creates the output directory next to the script.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+
- A filesystem that supports Unicode filenames.

## Usage

1. Download `Turkish_File_Generator.ps1`.
2. Open PowerShell in the folder where you saved the script.
3. Run:

   ```powershell
   .\Turkish_File_Generator.ps1
   ```

4. Enter the number of folders and files per folder.
5. Review the summary and enter `Y` to proceed, or `N` to cancel.

If script execution is restricted by your PowerShell execution policy, you may run it for the current process with:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\Turkish_File_Generator.ps1
```

Only use this if permitted by your organization's security policy.

## Output

The script creates a `Turkish_Test_Data` directory alongside the `.ps1` file.

Example structure:

```text
Turkish_Test_Data/
├── ÇĞÜŞİÖabc/
│   ├── Çalışmaİçin.txt
│   └── ÖğrenciŞarkı.txt
└── İstanbulĞü/
    ├── GüzelTürkiye.txt
    └── ŞekerÇikolata.txt
```

The names above are illustrative; actual names are randomly generated.

## Example

If you enter 10 folders and 20 files per folder, the script creates 10 folders containing 20 empty text files each (200 files total).

## Notes

- Files are empty; no file content is written.
- Folder and file names are randomly generated and may differ each time.
- The script does not intentionally overwrite existing files. A random name collision may cause creation to fail.
- Intended for testing Unicode/Turkish-character filename compatibility across Windows, NAS devices, SMB shares, backup software, and restore workflows.

## License

Add a license if you plan to distribute or publish these scripts.
