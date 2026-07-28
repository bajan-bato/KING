#!/usr/bin/env python3

import os
from pathlib import Path

ROOT_DIR = r"G:\My Drive\posaoKING\Skenirani dokumenti"
LOG_FILE = "deleted_docx_files.txt"

def find_docx_files(root):
    return list(root.rglob("*.docx"))

def write_log(file_list, log_path):
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"List of .docx files found in: {ROOT_DIR}\n")
        f.write(f"Total: {len(file_list)}\n\n")
        for fp in sorted(file_list):
            f.write(str(fp) + "\n")
    print(f"Log file saved: {log_path}")

def delete_files(file_list):
    deleted = 0
    errors = 0
    for idx, fp in enumerate(file_list, 1):
        try:
            fp.unlink()
            deleted += 1
            print(f"[{idx}/{len(file_list)}] Deleted: {fp.name}")
        except Exception as e:
            errors += 1
            print(f"Error deleting {fp}: {e}")
    return deleted, errors

def main():
    root = Path(ROOT_DIR)
    if not root.is_dir():
        print(f"Error: Directory {ROOT_DIR} does not exist.")
        return

    print(f"Searching: {root}")
    docx_files = find_docx_files(root)
    count = len(docx_files)

    if count == 0:
        print("No .docx files found.")
        return

    print(f"Found {count} .docx files.")

    log_path = LOG_FILE
    write_log(docx_files, log_path)

    print("\nFirst 10 files:")
    for f in docx_files[:10]:
        print(f)

    if count > 10:
        print(f"... and {count - 10} more.")

    confirm = input(f"\nAre you sure you want to delete ALL {count} .docx files? (yes/no): ")
    if confirm.lower() != "yes":
        print("Operation cancelled.")
        return

    print("\nDeleting files...")
    deleted, errors = delete_files(docx_files)
    print(f"\nDeleted: {deleted}, Errors: {errors}")

if __name__ == "__main__":
    main()