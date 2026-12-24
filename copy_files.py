import argparse
import os
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path, PureWindowsPath

if os.name != "nt":
    print("Error: This script is designed to run on Windows PCs only.")
    sys.exit(1)

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


def get_timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]


def print_status(folders_done: int, folders_total: int, files_done: int, files_total: int, failed: int):
    pct = (files_done / files_total * 100) if files_total > 0 else 100.0
    msg = (
        f"\rFolders [{folders_done}/{folders_total}], "
        f"Files [{files_done}/{files_total}], "
        f"Copy failed [{failed}], "
        f"Progress [{pct:6.2f}%]"
    )
    sys.stdout.write(msg.ljust(95))
    sys.stdout.flush()


def is_standard_path(path_str: str) -> bool:
    """Checks if a path is a standard drive letter or UNC path vs an MTP/Shell namespace path."""
    return bool(re.match(r"^([a-zA-Z]:\\|\\\\)", path_str)) and os.path.exists(path_str)


def normalize_extensions(ext_list: list[str] | None) -> set[str] | None:
    """Normalizes file extensions into lowercase with a leading dot (e.g., {'.jpg', '.heic', '.mov'})."""
    if not ext_list:
        return None
    normalized = set()
    for item in ext_list:
        for part in item.split(","):
            cleaned = part.strip().lower()
            if cleaned:
                if not cleaned.startswith("."):
                    cleaned = "." + cleaned
                normalized.add(cleaned)
    return normalized if normalized else None


def matches_extension(filename: str, allowed_exts: set[str] | None) -> bool:
    """Returns True if allowed_exts is None or the filename ends with one of the allowed extensions."""
    if not allowed_exts:
        return True
    return Path(filename).suffix.lower() in allowed_exts


def get_shell_folder(shell_app, path_str: str):
    """Resolves a standard path or a 'This PC\\Apple iPhone\\...' path into a Shell Folder object."""
    if os.path.exists(path_str):
        return shell_app.Namespace(os.path.abspath(path_str))

    clean_path = re.sub(r"^(This PC\\|Computer\\)", "", path_str, flags=re.IGNORECASE)
    parts = [p for p in clean_path.split("\\") if p]

    # 17 = ssfDRIVES (This PC)
    curr_folder = shell_app.Namespace(17)
    for part in parts:
        found = None
        for item in curr_folder.Items():
            if item.Name.lower() == part.lower():
                found = item.GetFolder
                break
        if found is None:
            return None
        curr_folder = found
    return curr_folder


def scan_standard_dir(src_root: Path, allowed_exts: set[str] | None = None):
    """Scans a normal Windows filesystem directory with optional extension filtering."""
    folders = set()
    files = []
    folders.add(Path("."))
    for root, dirs, filenames in os.walk(src_root):
        rel_root = Path(root).relative_to(src_root)
        folders.add(rel_root)
        for d in dirs:
            folders.add(rel_root / d)
        for f in filenames:
            if matches_extension(f, allowed_exts):
                files.append((rel_root / f, Path(root) / f))
    return len(folders), files


def scan_mtp_dir(shell_folder, rel_path: Path = Path("."), allowed_exts: set[str] | None = None):
    """Recursively scans a Windows Shell / MTP folder (e.g., iPhone) with optional extension filtering."""
    folder_count = 1
    files = []
    for item in shell_folder.Items():
        if item.IsFolder:
            sub_count, sub_files = scan_mtp_dir(item.GetFolder, rel_path / item.Name, allowed_exts)
            folder_count += sub_count
            files.extend(sub_files)
        else:
            if matches_extension(item.Name, allowed_exts):
                files.append((rel_path / item.Name, item))
    return folder_count, files


def copy_standard_files(src_root: Path, dst_root: Path, total_folders: int, file_list: list):
    """Copies files on standard Windows filesystems."""
    records = []
    completed_folders = set()
    files_done = 0
    failed = 0
    total_files = len(file_list)

    for rel_file, _ in file_list:
        (dst_root / rel_file.parent).mkdir(parents=True, exist_ok=True)

    print_status(0, total_folders, 0, total_files, 0)

    for rel_file, full_src in file_list:
        full_dst = dst_root / rel_file
        success = False
        try:
            shutil.copy2(full_src, full_dst)
            success = True
        except Exception:
            failed += 1

        files_done += 1
        completed_folders.add(rel_file.parent)
        print_status(len(completed_folders), total_folders, files_done, total_files, failed)

        records.append({
            "sourcePathFilename": str(full_src),
            "targetPathFilename": str(full_dst),
            "copySuccess": str(success),
        })

    print()
    return records


def copy_mtp_files(shell_app, src_str: str, dst_root: Path, total_folders: int, file_list: list):
    """Copies files from an MTP device (iPhone) to a standard Windows destination folder."""
    records = []
    completed_folders = set()
    files_done = 0
    failed = 0
    total_files = len(file_list)

    # Flags: 4 (No progress dialog) + 16 (Yes to All / overwrite silently) + 1024 (No error UI)
    COPY_FLAGS = 4 | 16 | 1024

    print_status(0, total_folders, 0, total_files, 0)

    for rel_file, shell_item in file_list:
        target_dir = dst_root / rel_file.parent
        target_dir.mkdir(parents=True, exist_ok=True)
        full_dst = target_dir / shell_item.Name
        full_src_display = str(PureWindowsPath(src_str) / PureWindowsPath(rel_file))
        success = False

        try:
            if full_dst.exists():
                full_dst.unlink()

            dst_shell_folder = shell_app.Namespace(str(target_dir.resolve()))
            dst_shell_folder.CopyHere(shell_item, COPY_FLAGS)

            src_size = getattr(shell_item, "Size", -1)

            # Wait up to 30 seconds for the file to appear and finish writing
            for _ in range(300):
                if full_dst.exists():
                    dst_size = full_dst.stat().st_size
                    if src_size == 0:
                        success = True
                        break
                    if src_size > 0 and dst_size >= src_size:
                        success = True
                        break
                    if src_size < 0 and dst_size > 0:
                        success = True
                        break
                time.sleep(0.1)

            # Handle cases where source size is unknown and file is legitimately 0 bytes
            if not success and full_dst.exists() and src_size <= 0:
                success = True
        except Exception:
            success = False

        if not success:
            failed += 1

        files_done += 1
        completed_folders.add(rel_file.parent)
        print_status(len(completed_folders), total_folders, files_done, total_files, failed)

        records.append({
            "sourcePathFilename": full_src_display,
            "targetPathFilename": str(full_dst.resolve()),
            "copySuccess": str(success),
        })

    print()
    return records


def remove_source_files(records: list, shell_app=None) -> list:
    """Removes successfully copied files from source without removing subfolders."""
    updated_records = []
    mtp_cache = {}

    for row in records:
        if row["copySuccess"].lower() != "true":
            row["removedFromSourceDir"] = "False"
            updated_records.append(row)
            continue

        src_path = row["sourcePathFilename"]
        removed = False

        if os.path.exists(src_path):
            try:
                os.remove(src_path)
                removed = True
            except Exception:
                removed = False
        elif HAS_WIN32:
            try:
                if shell_app is None:
                    shell_app = win32com.client.Dispatch("Shell.Application")
                parent_str = os.path.dirname(src_path)
                file_name = os.path.basename(src_path)

                if parent_str not in mtp_cache:
                    mtp_cache[parent_str] = get_shell_folder(shell_app, parent_str)

                parent_folder = mtp_cache[parent_str]
                if parent_folder is not None:
                    item = parent_folder.ParseName(file_name)
                    if item is not None:
                        item.InvokeVerb("delete")
                        time.sleep(0.15)
                        if parent_folder.ParseName(file_name) is None:
                            removed = True
            except Exception:
                removed = False

        row["removedFromSourceDir"] = str(removed)
        updated_records.append(row)

    return updated_records


def write_summary_md(target_dir: Path, records: list, include_removed_col: bool = False) -> Path:
    """Writes the markdown report table to target_directory/summary_[timestamp].md."""
    target_dir.mkdir(parents=True, exist_ok=True)
    summary_path = target_dir / f"summary_{get_timestamp()}.md"

    headers = ["sourcePathFilename", "targetPathFilename", "copySuccess"]
    if include_removed_col:
        headers.append("removedFromSourceDir")

    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]

    for r in records:
        row_vals = [
            r["sourcePathFilename"].replace("|", "\\|"),
            r["targetPathFilename"].replace("|", "\\|"),
            r["copySuccess"],
        ]
        if include_removed_col:
            row_vals.append(r.get("removedFromSourceDir", "False"))
        lines.append("| " + " | ".join(row_vals) + " |")

    summary_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return summary_path


def find_latest_summary(search_dir: Path):
    """Finds the most recent summary_*.md file in the target directory."""
    if not search_dir.exists():
        return None
    summaries = sorted(search_dir.glob("summary_*.md"), key=lambda p: p.stat().st_mtime, reverse=True)
    return summaries[0] if summaries else None


def parse_summary_md(summary_path: Path):
    """Parses the markdown table from an existing summary file."""
    lines = [line.strip() for line in summary_path.read_text(encoding="utf-8").splitlines() if line.strip()]
    if len(lines) < 3:
        return [], []

    headers = [h.strip() for h in lines[0].strip("|").split("|")]
    records = []
    for line in lines[2:]:
        cols = [c.strip() for c in line.strip("|").split("|")]
        if len(cols) >= 3:
            entry = {
                "sourcePathFilename": cols[0].replace("\\|", "|"),
                "targetPathFilename": cols[1].replace("\\|", "|"),
                "copySuccess": cols[2],
            }
            if len(cols) >= 4:
                entry["removedFromSourceDir"] = cols[3]
            records.append(entry)
    return headers, records


def handle_deferred_removal(target_dir: Path):
    """Handles execution when --removeFiles 2 is run on an existing summary report."""
    latest_summary = find_latest_summary(target_dir)
    if latest_summary is None or not latest_summary.exists():
        print(f"No summary file found in '{target_dir}'. Exiting.")
        sys.exit(0)

    headers, records = parse_summary_md(latest_summary)
    if "removedFromSourceDir" in headers:
        print(f"Summary '{latest_summary.name}' already contains 'removedFromSourceDir'. Exiting.")
        sys.exit(0)

    print(f"Processing file removal from latest summary: {latest_summary.name}")
    updated_records = remove_source_files(records)

    time.sleep(0.01)
    new_summary = write_summary_md(target_dir, updated_records, include_removed_col=True)
    print(f"Removal complete. Updated summary saved to: {new_summary}")


def main():
    parser = argparse.ArgumentParser(
        description="Recursively copy files from source to target on Windows with summary reporting."
    )
    parser.add_argument(
        "source",
        nargs="?",
        help="Source directory path (e.g., D:\\Photos or 'This PC\\Apple iPhone\\Internal Storage\\DCIM')",
    )
    parser.add_argument(
        "target",
        nargs="?",
        help="Target directory path (e.g., C:\\Backup\\Photos)",
    )
    parser.add_argument(
        "--targetDir",
        "--target",
        dest="target_flag",
        help="Custom target directory path (especially useful with standalone '--removeFiles 2')",
    )
    parser.add_argument(
        "--extensions",
        "--ext",
        dest="extensions",
        nargs="+",
        help="Filter specific file extensions (e.g., --extensions .jpg .heic .mov or --extensions jpg,heic,mov)",
    )
    parser.add_argument(
        "--removeFiles",
        "--removeFile",
        dest="remove_files",
        type=int,
        choices=[0, 1, 2],
        default=0,
        help="0 (default): ask to remove copied files; 1: do not remove; 2: remove copied files automatically",
    )

    args = parser.parse_args()

    # Standalone --removeFiles 2 mode (no source directory supplied)
    if args.remove_files == 2 and args.source is None and args.target is None:
        if args.target_flag:
            deferred_target = Path(args.target_flag)
        else:
            default_target = Path.cwd() / "target_directory"
            deferred_target = default_target if default_target.exists() else Path.cwd()
        handle_deferred_removal(deferred_target)
        return

    # --removeFiles 2 with 1 positional argument treated as target directory (if --targetDir not used)
    if args.remove_files == 2 and args.source is not None and args.target is None and not args.target_flag:
        handle_deferred_removal(Path(args.source))
        return

    resolved_target = args.target_flag or args.target

    if not args.source or not resolved_target:
        parser.error("source and target directories are required unless running standalone '--removeFiles 2'.")

    src_str = args.source
    dst_root = Path(resolved_target)
    dst_root.mkdir(parents=True, exist_ok=True)
    allowed_exts = normalize_extensions(args.extensions)

    if allowed_exts:
        print(f"Filtering file extensions: {', '.join(sorted(allowed_exts))}")

    shell_app = None

    if is_standard_path(src_str):
        src_root = Path(src_str)
        print("Scanning source directory...")
        total_folders, file_list = scan_standard_dir(src_root, allowed_exts=allowed_exts)
        records = copy_standard_files(src_root, dst_root, total_folders, file_list)
    else:
        if not HAS_WIN32:
            print("Error: Source is not a standard drive path and 'pywin32' is not installed for MTP/iPhone access.")
            sys.exit(1)
        shell_app = win32com.client.Dispatch("Shell.Application")
        src_shell = get_shell_folder(shell_app, src_str)
        if src_shell is None:
            print(f"Error: Could not locate source path '{src_str}'.")
            sys.exit(1)
        print("Scanning MTP/Shell source directory (this may take a moment for iPhones)...")
        total_folders, file_list = scan_mtp_dir(src_shell, allowed_exts=allowed_exts)
        records = copy_mtp_files(shell_app, src_str, dst_root, total_folders, file_list)

    should_remove = False
    include_removed_col = False

    if args.remove_files == 1:
        should_remove = False
    elif args.remove_files == 2:
        should_remove = True
        include_removed_col = True
    else:
        answer = input("Would you like to remove the successfully copied files from the source directory? (y/n): ").strip().lower()
        if answer in ("y", "yes"):
            should_remove = True
            include_removed_col = True

    if should_remove:
        print("Removing successfully copied files from source directory (subfolders preserved)...")
        records = remove_source_files(records, shell_app=shell_app)

    summary_file = write_summary_md(dst_root, records, include_removed_col=include_removed_col)
    print(f"Summary report written to: {summary_file}")


if __name__ == "__main__":
    main()
