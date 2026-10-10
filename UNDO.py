#!/usr/bin/env python3

import os
import shutil

SOURCE_BASE = r"G:/My Drive/posaoKING/Skenirani dokumenti"
DEST_BASE = r"G:/My Drive/posaoKING/ELO serijski"

GROUPS = ["G1", "G2"]

def copy_structure(src_root, dst_root):
    if not os.path.isdir(src_root):
        print(f"Error: Source directory not found: {src_root}")
        return

    print(f"Source: {src_root}")
    print(f"Destination: {dst_root}")

    # Count total directories to copy
    total_dirs = 0
    for root, dirs, files in os.walk(src_root):
        for d in dirs:
            total_dirs += 1

    if total_dirs == 0:
        print("No subdirectories found.")
        return

    print(f"Will create {total_dirs} directories.")
    confirm = input("Proceed? (yes/no): ")
    if confirm.lower() != "yes":
        print("Aborted.")
        return

    created = 0
    for root, dirs, files in os.walk(src_root):
        for d in dirs:
            src_dir = os.path.join(root, d)
            rel_path = os.path.relpath(src_dir, src_root)
            dst_dir = os.path.join(dst_root, rel_path)
            try:
                os.makedirs(dst_dir, exist_ok=True)
                created += 1
                print(f"Created: {dst_dir}")
            except Exception as e:
                print(f"Error creating {dst_dir}: {e}")

    print(f"Done. Created {created} directories.")

def main():
    for group in GROUPS:
        src = os.path.join(SOURCE_BASE, group)
        dst = os.path.join(DEST_BASE, group)
        copy_structure(src, dst)

if __name__ == "__main__":
    main()