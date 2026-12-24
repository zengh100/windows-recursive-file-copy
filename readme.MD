# Windows Recursive File Copy & Cleanup Tool

A Windows-only command-line tool to recursively copy files from a source directory (including connected MTP devices like an iPhone) to a target directory, preserving subfolder structures, showing single-line live progress, and generating Markdown audit reports.

## Features
- **Windows Native & MTP Support:** Works with standard drive letters (`C:\`, `D:\`), network shares (`\\Server\Share`), and Windows Explorer device paths (`This PC\Apple iPhone\Internal Storage\DCIM`).
- **Silent Overwrite:** Overwrites existing files in the target directory without pausing.
- **Single-Line Live Progress:** Displays real-time folder count, file count, failures, and completion percentage on a single console line.
- **Markdown Summary Audit:** Saves a timestamped report (`summary_YYYYMMDD_HHMMSS_mmm.md`) in the target directory.
- **Safe Source Cleanup:** Deletes only successfully copied files while leaving subfolders intact, skipping locked or protected files silently.

## Environment Setup
1. Ensure **Python 3.10 or newer** is installed on your Windows PC.
2. Run `setup.bat` by double-clicking it or executing it in Command Prompt:
   ```cmd
   setup.bat
   ```
   This creates a `.venv` folder and installs `pywin32` (required for communicating with iPhones/MTP devices via Windows Shell).

## Usage

### 1. Interactive Mode (`--removeFiles 0`, Default)
Copies files and prompts you at the end whether to delete the copied files from the source:
```cmd
.venv\Scripts\python.exe copy_files.py "D:\SourceFolder" "E:\TargetFolder"
```

### 2. Copy Only (`--removeFiles 1`)
Copies files and leaves all source files untouched:
```cmd
.venv\Scripts\python.exe copy_files.py "D:\SourceFolder" "E:\TargetFolder" --removeFiles 1
```

### 3. Copy and Automatically Remove Source Files (`--removeFiles 2`)
Copies files and immediately deletes successfully copied files from the source:
```cmd
.venv\Scripts\python.exe copy_files.py "This PC\Apple iPhone\Internal Storage\DCIM\100APPLE" "C:\Users\You\Pictures\iPhoneBackup" --removeFiles 2
```

### 4. Deferred Cleanup from Latest Summary (`--removeFiles 2` without source/target)
If you previously ran the script with `--removeFiles 1` (or answered `n` to the prompt), you can delete the copied files later using the latest summary report:
```cmd
cd C:\Users\You\Pictures\iPhoneBackup
C:\Path\To\.venv\Scripts\python.exe C:\Path\To\copy_files.py --removeFiles 2
```
- Reads the newest `summary_*.md` in the current directory (or `.\target_directory` if present).
- Exits immediately if no summary exists or if `removedFromSourceDir` is already present.
- Deletes successfully copied files and generates a new summary file with a new timestamp containing the `removedFromSourceDir` column.

## Notes for iPhone Users
- Unlock your iPhone and tap **Trust** when connecting via USB before running the script.
- Apple iOS restricts deleting certain system-managed albums or Live Photo components over USB; the script will silently skip any file iOS refuses to delete and mark `removedFromSourceDir` as `False` in the summary table.
