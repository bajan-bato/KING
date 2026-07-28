from pathlib import Path
import hashlib
import shutil
from collections import defaultdict
import re
import os
import csv
from datetime import datetime


# =========================
# CONFIG
# =========================

# Change this to the folder you want to clean.
# It will scan this folder AND all subfolders.
ROOT_FOLDER = Path(r"G:\My Drive\posaoKING")

# Duplicates are moved here first.
# They are NOT permanently deleted.
DUPLICATE_OUTPUT_FOLDER = ROOT_FOLDER / "_DUPLICATES_TO_DELETE"

# First run with True.
# It only prints what it would do and writes a report.
DRY_RUN = False

# Keep policy:
# "unsuffixed_first" = prefer keeping file.docx over file (1).docx / file (2).docx
# "oldest" = keep oldest modified file
# "newest" = keep newest modified file
KEEP_POLICY = "unsuffixed_first"

# Ignore Windows/system junk files.
IGNORE_FILENAMES = {
    "desktop.ini",
    "thumbs.db",
    ".ds_store",
}

# Optional: ignore temporary files.
IGNORE_SUFFIXES = {
    ".tmp",
    ".temp",
    ".crdownload",
    ".part",
}

# Report file.
REPORT_FILE = ROOT_FOLDER / "dedupe_report.csv"


# =========================
# HELPERS
# =========================

def normalize_drive_duplicate_name(filename):
    """
    Google Drive web can have files with the exact same name in the same folder.

    Google Drive for Desktop on Windows may show them as:
        file.docx
        file (1).docx
        file (2).docx

    This normalizes them back to:
        file.docx

    Also handles files without extensions:
        file
        file (1)
        file (2)
    """
    return re.sub(r" \(\d+\)(?=(\.[^.]+)?$)", "", filename)


def folder_key(path):
    """
    Returns a normalized identity for the file's direct parent folder.

    This is the most important safety rule:
    duplicates are only compared if this value is identical.
    """
    return os.path.normcase(os.path.abspath(str(path.parent)))


def file_hash(path, chunk_size=1024 * 1024):
    """
    Hash file content using SHA-256.
    """
    hasher = hashlib.sha256()

    with path.open("rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            hasher.update(chunk)

    return hasher.hexdigest()


def is_inside(child, parent):
    """
    True if child is inside parent.
    """
    try:
        child.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def should_ignore_file(path):
    """
    Skip system/temp files and anything already inside the duplicate folder.
    """
    name_lower = path.name.lower()
    suffix_lower = path.suffix.lower()

    if name_lower in IGNORE_FILENAMES:
        return True

    if suffix_lower in IGNORE_SUFFIXES:
        return True

    if DUPLICATE_OUTPUT_FOLDER.exists() and is_inside(path, DUPLICATE_OUTPUT_FOLDER):
        return True

    return False


def unique_destination_path(destination):
    """
    If destination already exists, create a safe unique path.
    """
    if not destination.exists():
        return destination

    parent = destination.parent
    stem = destination.stem
    suffix = destination.suffix

    counter = 1
    while True:
        candidate = parent / f"{stem}__duplicate_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def move_duplicate_to_safe_folder(file_path):
    """
    Move duplicate into _DUPLICATES_TO_DELETE while preserving relative folder path.
    """
    relative_path = file_path.relative_to(ROOT_FOLDER)
    destination = DUPLICATE_OUTPUT_FOLDER / relative_path
    destination = unique_destination_path(destination)

    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(file_path), str(destination))

    return destination


def choose_file_to_keep(files, normalized_name):
    """
    Decide which file stays in the original folder.

    Default behavior:
    - Prefer the unsuffixed filename, e.g. file.docx
    - If no unsuffixed file exists, keep the oldest modified file
    """
    files = list(files)

    if KEEP_POLICY == "newest":
        return max(files, key=lambda p: p.stat().st_mtime)

    if KEEP_POLICY == "oldest":
        return min(files, key=lambda p: p.stat().st_mtime)

    if KEEP_POLICY == "unsuffixed_first":
        exact_name_matches = [
            p for p in files
            if p.name.lower() == normalized_name.lower()
        ]

        if exact_name_matches:
            return min(exact_name_matches, key=lambda p: p.stat().st_mtime)

        return min(files, key=lambda p: p.stat().st_mtime)

    raise ValueError(f"Unknown KEEP_POLICY: {KEEP_POLICY}")


def write_report(rows):
    """
    Write a CSV report of what was found/moved.
    """
    REPORT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with REPORT_FILE.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow([
            "timestamp",
            "dry_run",
            "action",
            "folder",
            "normalized_filename",
            "keep_file",
            "duplicate_file",
            "duplicate_destination",
            "size_bytes",
            "sha256",
            "note",
        ])

        for row in rows:
            writer.writerow(row)


# =========================
# MAIN
# =========================

def main():
    if not ROOT_FOLDER.exists():
        raise FileNotFoundError(f"ROOT_FOLDER not found: {ROOT_FOLDER}")

    print(f"Scanning root folder:")
    print(f"  {ROOT_FOLDER}")
    print()
    print(f"Dry run:")
    print(f"  {DRY_RUN}")
    print()
    print("Safety rule:")
    print("  Files are only compared if they are in the EXACT SAME FOLDER.")
    print("  Cross-folder duplicates are impossible in this script.")
    print()

    all_files = [
        p for p in ROOT_FOLDER.rglob("*")
        if p.is_file() and not should_ignore_file(p)
    ]

    print(f"Files scanned:")
    print(f"  {len(all_files)}")
    print()

    # First grouping:
    # same exact folder + same normalized filename + same size
    groups = defaultdict(list)

    for path in all_files:
        try:
            normalized_name = normalize_drive_duplicate_name(path.name)
            size = path.stat().st_size

            key = (
                folder_key(path),
                normalized_name.lower(),
                size,
            )

            groups[key].append(path)

        except Exception as e:
            print(f"Could not read metadata:")
            print(f"  {path}")
            print(f"  {e}")
            print()

    duplicates_to_move = []
    report_rows = []

    timestamp = datetime.now().isoformat(timespec="seconds")

    # Second grouping:
    # same content hash inside those folder/name/size groups
    for key, paths in groups.items():
        if len(paths) < 2:
            continue

        group_folder, normalized_name_lower, size = key

        hash_groups = defaultdict(list)

        for path in paths:
            try:
                h = file_hash(path)
                hash_groups[h].append(path)
            except Exception as e:
                print(f"Could not hash file:")
                print(f"  {path}")
                print(f"  {e}")
                print()

        for sha256, same_content_files in hash_groups.items():
            if len(same_content_files) < 2:
                continue

            normalized_name = normalize_drive_duplicate_name(same_content_files[0].name)
            keep_file = choose_file_to_keep(same_content_files, normalized_name)

            for candidate in same_content_files:
                if candidate == keep_file:
                    continue

                # ABSOLUTE HARD SAFETY CHECK.
                # If this ever fails, the script refuses to move the file.
                if folder_key(candidate) != folder_key(keep_file):
                    print("SAFETY SKIP - different folders detected:")
                    print(f"  KEEP: {keep_file}")
                    print(f"  DUPE: {candidate}")
                    print()

                    report_rows.append([
                        timestamp,
                        DRY_RUN,
                        "SAFETY_SKIP_DIFFERENT_FOLDER",
                        group_folder,
                        normalized_name,
                        str(keep_file),
                        str(candidate),
                        "",
                        size,
                        sha256,
                        "Candidate and keep file are not in the same folder.",
                    ])

                    continue

                duplicates_to_move.append((keep_file, candidate, normalized_name, size, sha256))

                print("DUPLICATE FOUND")
                print(f"  FOLDER: {candidate.parent}")
                print(f"  KEEP:   {keep_file.name}")
                print(f"  DUPE:   {candidate.name}")
                print()

                report_rows.append([
                    timestamp,
                    DRY_RUN,
                    "WOULD_MOVE" if DRY_RUN else "PENDING_MOVE",
                    str(candidate.parent),
                    normalized_name,
                    str(keep_file),
                    str(candidate),
                    "",
                    size,
                    sha256,
                    "Same folder, same normalized name, same size, same hash.",
                ])

    print()
    print(f"Duplicate files found:")
    print(f"  {len(duplicates_to_move)}")
    print()

    if DRY_RUN:
        write_report(report_rows)

        print("Dry run only. No files were moved.")
        print()
        print(f"Report written to:")
        print(f"  {REPORT_FILE}")
        print()
        print("Review the report. If it looks correct, set:")
        print("  DRY_RUN = False")
        print("and run again.")
        return

    DUPLICATE_OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    moved_count = 0
    failed_count = 0

    final_report_rows = []

    for keep_file, duplicate_file, normalized_name, size, sha256 in duplicates_to_move:
        try:
            # Second hard safety check immediately before moving.
            if folder_key(duplicate_file) != folder_key(keep_file):
                print("SAFETY SKIP BEFORE MOVE - different folders detected:")
                print(f"  KEEP: {keep_file}")
                print(f"  DUPE: {duplicate_file}")
                print()

                final_report_rows.append([
                    timestamp,
                    DRY_RUN,
                    "SAFETY_SKIP_BEFORE_MOVE",
                    str(duplicate_file.parent),
                    normalized_name,
                    str(keep_file),
                    str(duplicate_file),
                    "",
                    size,
                    sha256,
                    "Move blocked because files are not in the same folder.",
                ])

                continue

            destination = move_duplicate_to_safe_folder(duplicate_file)
            moved_count += 1

            print("MOVED DUPLICATE")
            print(f"  FROM: {duplicate_file}")
            print(f"  TO:   {destination}")
            print()

            final_report_rows.append([
                timestamp,
                DRY_RUN,
                "MOVED",
                str(keep_file.parent),
                normalized_name,
                str(keep_file),
                str(duplicate_file),
                str(destination),
                size,
                sha256,
                "Moved duplicate to safe folder.",
            ])

        except Exception as e:
            failed_count += 1

            print("FAILED TO MOVE")
            print(f"  FILE: {duplicate_file}")
            print(f"  ERROR: {e}")
            print()

            final_report_rows.append([
                timestamp,
                DRY_RUN,
                "FAILED",
                str(duplicate_file.parent),
                normalized_name,
                str(keep_file),
                str(duplicate_file),
                "",
                size,
                sha256,
                str(e),
            ])

    write_report(report_rows + final_report_rows)

    print("Done.")
    print()
    print(f"Moved duplicates:")
    print(f"  {moved_count}")
    print()
    print(f"Failed moves:")
    print(f"  {failed_count}")
    print()
    print(f"Moved duplicates are here:")
    print(f"  {DUPLICATE_OUTPUT_FOLDER}")
    print()
    print(f"Report written to:")
    print(f"  {REPORT_FILE}")
    print()
    print("After reviewing the moved files, you can manually delete _DUPLICATES_TO_DELETE.")


if __name__ == "__main__":
    main()