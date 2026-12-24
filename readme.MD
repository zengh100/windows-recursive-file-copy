# Windows Recursive File Copy & Cleanup Tool

A Windows-only command-line tool to recursively copy files from a source directory (including connected MTP devices like an iPhone) to a target directory, preserving subfolder structures, showing single-line live progress, and generating Markdown audit reports.

## Features
- **Windows Native & MTP Support:** Works with standard drive letters (`C:\`, `D:\`), network shares (`\\Server\Share`), and Windows Explorer device paths (`This PC\Apple iPhone\Internal Storage\DCIM`).
- **File Extension Filtering (`--extensions`):** Copy only specific file types (e.g., `.jpg`, `.heic`, `.mov`) while ignoring unwanted files.
- **Resume / Skip Existing (`--skipExisting`):** Skips files that already exist in the target directory (including 0-byte files), logging `copySuccess` as `skipped` and `removedFromSourceDir` as `False` unless `--removeSkipped` is specified.
- **Silent Overwrite (Default):** Overwrites existing files in the target directory without pausing when `--skipExisting` is not used.
- **Single-Line Live Progress:** Displays real-time folder count, file count, skipped count, failures, elapsed time (`HH:MM:SS`), and completion percentage on a single console line for both copying and source cleanup.
- **Markdown Summary Audit:** Saves a timestamped report (`summary_YYYYMMDD_HHMMSS_mmm.md`) in the target directory.
- **Fast Batched Silent Source Cleanup (`--removeFiles` & `--removeSkipped`):** Groups MTP/iPhone deletions by folder with folder-lookup caching and executes batched `IFileOperation` transactions (`batch_size=100`) without per-file confirmation popups, leaving subfolders intact and skipping locked or protected files silently.

## Environment Setup
1. Ensure **Python 3.10 or newer** is installed on your Windows PC.
2. Run `setup.bat` by double-clicking it or executing it in Command Prompt:
   ```cmd
   setup.bat
   ```
   This detects `py -3` (or falls back to `python`), creates a `.venv` virtual environment, and installs `pywin32` (required for communicating with iPhones/MTP devices via Windows Shell).

## Quick-Run Batch Wrappers
Two convenience scripts are included for one-click transfers without manually activating `.venv`. Both pass `--skipExisting` by default and verify that `.venv` exists before running. Edit `SOURCE_DIR`, `TARGET_DIR`, or `EXTENSIONS` at the top of either file before running:

- **`run_copy.bat`**: Copies all new files from `SOURCE_DIR` to `TARGET_DIR` (`--skipExisting` enabled).
- **`run_copy-v2.bat`**: Copies only specified file extensions (`.jpg .heic .mov` by default) from `SOURCE_DIR` to `TARGET_DIR` (`--skipExisting` enabled).

You can also pass extra CLI flags directly to either wrapper:
```cmd
run_copy-v2.bat --removeFiles 2 --removeSkipped
```

## CLI Usage

### 1. Interactive Mode (`--removeFiles 0`, Default)
Copies files and prompts you once at the end whether to silently delete the copied files from the source:
```cmd
.venv\Scripts\python.exe copy_files.py "D:\SourceFolder" "E:\TargetFolder"
```

### 2. Resume Interrupted Transfers (`--skipExisting` / `--skip`)
Skips any file already present in the target directory (even 0-byte files) so interrupted transfers finish quickly without re-copying or stalling on empty placeholders:
```cmd
.venv\Scripts\python.exe copy_files.py "This PC\Apple iPhone\Internal Storage\202601_a" "I:\album\fromIphone13Hairong\202601_a" --skipExisting
```
- Logs `copySuccess` as `skipped` and `removedFromSourceDir` as `False`.
- Skipped files are left on the source device unless `--removeSkipped` is also passed.

### 3. Resume and Remove Both Copied & Skipped Files (`--skipExisting` + `--removeSkipped`)
Finishes copying any remaining files and silently deletes both newly copied (`True`) and previously copied (`skipped`) files from the source:
```cmd
.venv\Scripts\python.exe copy_files.py "This PC\Apple iPhone\Internal Storage\202601_a" "I:\album\fromIphone13Hairong\202601_a" --skipExisting --removeSkipped --removeFiles 2
```

### 4. Filter Specific File Types (`--extensions` / `--ext`)
Copy only photos and videos (`.jpg`, `.heic`, `.mov`) from your iPhone:
```cmd
.venv\Scripts\python.exe copy_files.py "This PC\Apple iPhone\Internal Storage\DCIM" "C:\Backups\iPhone" --extensions .jpg .heic .mov --removeFiles 1
```
*(You can pass space-separated or comma-separated extensions, with or without leading dots, such as `--ext jpg,heic,mov`.)*

### 5. Copy Only (`--removeFiles 1`)
Copies files and leaves all source files untouched:
```cmd
.venv\Scripts\python.exe copy_files.py "D:\SourceFolder" "E:\TargetFolder" --removeFiles 1
```

### 6. Copy and Automatically Remove Source Files (`--removeFiles 2`)
Copies files and immediately deletes newly copied files (`copySuccess` = `True`) silently from the source:
```cmd
.venv\Scripts\python.exe copy_files.py "This PC\Apple iPhone\Internal Storage\DCIM\100APPLE" "C:\Users\You\Pictures\iPhoneBackup" --removeFiles 2
```

### 7. Deferred Cleanup from Latest Summary (`--removeFiles 2` + `--targetDir`)
If you previously ran the script with `--removeFiles 1` (or answered `n` to the prompt), you can silently delete the copied files later by pointing `--targetDir` to your backup folder (add `--removeSkipped` if you also want `skipped` rows removed):
```cmd
.venv\Scripts\python.exe copy_files.py --removeFiles 2 --removeSkipped --targetDir "C:\Users\You\Pictures\iPhoneBackup"
```
- Reads the newest `summary_*.md` in the specified `--targetDir` (or defaults to `.\target_directory` / current directory if omitted).
- Exits immediately if no summary exists or if `removedFromSourceDir` is already present.
- Silently deletes eligible files in batches and generates a new summary file with a new timestamp containing the `removedFromSourceDir` column.

## Notes for iPhone Users
- Unlock your iPhone and tap **Trust** when connecting via USB before running the script.
- Apple iOS restricts deleting certain system-managed albums or Live Photo components over USB; the script will silently skip any file iOS refuses to delete and mark `removedFromSourceDir` as `False` in the summary table.
