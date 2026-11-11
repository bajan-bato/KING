#!/usr/bin/env python3
"""
Split scanned PDF(s) into groups using OCR.space API.

Finds:
  - "Evidencijska lista XXX-YYYY"
  - "Grupa 1" / "Grupa 2"

Looks up model / Tip opreme from Excel.

IMPORTANT OUTPUT BEHAVIOR:
  - Each input PDF gets its own output folder:
        out/<source_pdf_name_without_extension>/

  - If pages before the first marker have no marker, each is saved separately:
        UNMARKED_page_001.pdf
        UNMARKED_page_002.pdf

  - Example:
        [no mark], [no mark], [found], [no mark]

    becomes:
        UNMARKED_page_001.pdf
        UNMARKED_page_002.pdf
        G1 ELO <found>.pdf       # contains found page + following no-mark page

  - If no markers are found in the whole PDF, every page is saved separately.

Flags files with detailed reasons:
  - single page
  - no markers found
  - leading no-marker pages
  - >2 pages but only 1 marker
  - duplicate EL-ID inside the same file
  - duplicate EL-ID across different files
"""

import os
import re
import sys
import csv
import time
import argparse
import tempfile
from io import BytesIO
from typing import List, Tuple, Optional, Dict

import requests
import pandas as pd
from PIL import Image
from pdf2image import convert_from_path
from PyPDF2 import PdfReader, PdfWriter


# ============================================================
# API CONFIGURATION
# ============================================================

KEYS = ["K8915264479049388957", "K8592081237341188957", "K8207779813290988957"]
API_KEY = KEYS[0]
OCR_API_URL = "https://api.ocr.space/parse/image"
OCR_ENGINE = 2
LANGUAGE = ""
MAX_RETRIES = 3
RETRY_DELAY = 1

request_count = 0


# ============================================================
# EXCEL CONFIGURATION
# ============================================================

EXCEL_PATH = "data/CARNET_G1_G2_plan aneks_v0.10.xlsx"

EXCEL_SHEETS = {
    1: "G1_ planiranje",
    2: "G2_ planiranje",
}

EXCEL_EL_COL = 2
EXCEL_ID_COL = 3
EXCEL_MODEL_COL = 6

# ============================================================


def safe_filename(name: str, default: str = "file") -> str:
    name = str(name or "").strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    name = re.sub(r"\s+", " ", name).strip()
    name = name.rstrip(". ")
    return name or default


def unique_path(path: str) -> str:
    if not os.path.exists(path):
        return path

    folder = os.path.dirname(path)
    base = os.path.basename(path)
    stem, ext = os.path.splitext(base)

    counter = 2
    while True:
        candidate = os.path.join(folder, f"{stem}__{counter}{ext}")
        if not os.path.exists(candidate):
            return candidate
        counter += 1


def get_source_output_dir(output_root: str, input_pdf: str) -> str:
    """
    For each source PDF, create:
        output_root/<pdf_name_without_extension>/
    """
    pdf_stem = os.path.splitext(os.path.basename(input_pdf))[0]
    folder_name = safe_filename(pdf_stem, default="pdf")

    source_output_dir = os.path.join(output_root, folder_name)
    os.makedirs(source_output_dir, exist_ok=True)

    return source_output_dir


def get_image_size_kb(img: Image.Image, fmt: str = "JPEG", quality: int = 85) -> float:
    buf = BytesIO()
    img.save(buf, format=fmt, quality=quality, optimize=True)
    size = buf.tell() / 1024
    buf.close()
    return size


def compress_image_for_api(image: Image.Image, max_size_kb: int = 900) -> Image.Image:
    """
    OCR.space free API can fail on large images.
    This compresses/resizes before upload.
    """
    if image.mode in ("RGBA", "P"):
        image = image.convert("RGB")

    if get_image_size_kb(image, "JPEG", 85) <= max_size_kb:
        return image

    for q in [75, 65, 55, 45, 35, 25]:
        if get_image_size_kb(image, "JPEG", q) <= max_size_kb:
            buf = BytesIO()
            image.save(buf, format="JPEG", quality=q, optimize=True)
            buf.seek(0)
            return Image.open(buf).convert("RGB")

    scale = 0.8
    while scale > 0.3:
        new_w = int(image.width * scale)
        new_h = int(image.height * scale)

        resized = image.resize((new_w, new_h), Image.LANCZOS)

        if get_image_size_kb(resized, "JPEG", 65) <= max_size_kb:
            return resized

        scale -= 0.1

    max_dim = 1200
    if image.width > max_dim or image.height > max_dim:
        ratio = max_dim / max(image.width, image.height)
        new_w = int(image.width * ratio)
        new_h = int(image.height * ratio)
        image = image.resize((new_w, new_h), Image.LANCZOS)

    return image


def ocr_image_from_api(image: Image.Image) -> str:
    """
    Send one page image to OCR.space API using the first available API key.
    If a key fails due to quota/limit, it will try the next key from KEYS.
    Returns parsed text or empty string.
    """
    global request_count

    image = compress_image_for_api(image)

    # Try each API key in order
    for key_index, api_key in enumerate(KEYS):
        for attempt in range(MAX_RETRIES):
            tmp_path = None
            try:
                with tempfile.NamedTemporaryFile(suffix=".jpg", delete=False) as tmp:
                    image.save(tmp.name, format="JPEG", quality=85, optimize=True)
                    tmp_path = tmp.name

                with open(tmp_path, "rb") as f:
                    files = {"file": f}
                    data = {
                        "apikey": api_key,
                        "OCREngine": OCR_ENGINE,
                        "isOverlayRequired": False,
                    }
                    if LANGUAGE:
                        data["language"] = LANGUAGE

                    response = requests.post(
                        OCR_API_URL,
                        files=files,
                        data=data,
                        timeout=60,
                    )

                if response.status_code != 200:
                    print(f" HTTP {response.status_code}", end="")
                    # If it's a 429 (Too Many Requests) or other quota-related, switch key immediately
                    if response.status_code == 429:
                        break  # break retry loop, go to next key
                    if attempt < MAX_RETRIES - 1:
                        time.sleep(RETRY_DELAY * (attempt + 1))
                        continue
                    else:
                        break  # move to next key after retries exhausted

                try:
                    result = response.json()
                except ValueError:
                    print(" Non-JSON response", end="")
                    if attempt < MAX_RETRIES - 1:
                        time.sleep(RETRY_DELAY * (attempt + 1))
                        continue
                    else:
                        break

                if not isinstance(result, dict):
                    print(f" Unexpected response type: {type(result)}", end="")
                    break

                if result.get("IsErroredOnProcessing"):
                    raw_error = result.get("ErrorMessage", ["Unknown"])
                    if isinstance(raw_error, list) and raw_error:
                        error_msg = str(raw_error[0])
                    else:
                        error_msg = str(raw_error)

                    print(f" OCR error: {error_msg[:100]}", end="")

                    # If error indicates limit/quota, switch key
                    if "limit" in error_msg.lower() or "quota" in error_msg.lower():
                        print(f" (quota limit for key {api_key[-4:]})", end="")
                        break  # try next key

                    if attempt < MAX_RETRIES - 1:
                        time.sleep(RETRY_DELAY * (attempt + 1))
                        continue
                    else:
                        break

                parsed_results = result.get("ParsedResults") or []
                if not parsed_results:
                    print(" No ParsedResults", end="")
                    if attempt < MAX_RETRIES - 1:
                        time.sleep(RETRY_DELAY * (attempt + 1))
                        continue
                    else:
                        break

                # Success
                request_count += 1
                return parsed_results[0].get("ParsedText", "") or ""

            except Exception as e:
                print(f" Exception: {e}", end="")
                if attempt < MAX_RETRIES - 1:
                    time.sleep(RETRY_DELAY * (attempt + 1))
                    continue
                else:
                    break

            finally:
                if tmp_path and os.path.exists(tmp_path):
                    try:
                        os.unlink(tmp_path)
                    except PermissionError:
                        pass

    # All keys exhausted
    print("\nAll API keys exhausted or failed.")
    return ""

def find_title_and_group(text: str) -> Tuple[Optional[str], Optional[int]]:
    """
    Find:
        Evidencijska lista 300a-1234
        Grupa 1

    Returns:
        ("300a-1234", 1)
    """
    title_pattern = re.compile(
        r"Evidencijska lista\s+([0-9]+[a-z]?)\s*[-–]\s*([0-9]{1,4})",
        re.IGNORECASE,
    )

    title_match = title_pattern.search(text)
    title_str = None

    if title_match:
        title_str = f"{title_match.group(1)}-{title_match.group(2)}"

    group_pattern = re.compile(r"Grupa\s*([12])", re.IGNORECASE)
    group_match = group_pattern.search(text)
    group_num = int(group_match.group(1)) if group_match else None

    return title_str, group_num


def load_excel_lookup(excel_path: str) -> Dict[Tuple[int, str, str], str]:
    """
    Load lookup:
        (group, EL, ID) -> model / Tip opreme

    Uses top-level editable variables:
        EXCEL_SHEETS
        EXCEL_EL_COL
        EXCEL_ID_COL
        EXCEL_MODEL_COL
    """
    lookup = {}

    max_needed_col = max(EXCEL_EL_COL, EXCEL_ID_COL, EXCEL_MODEL_COL)

    for group, sheet_name in EXCEL_SHEETS.items():
        try:
            df = pd.read_excel(
                excel_path,
                sheet_name=sheet_name,
                header=None,
                dtype=str,
                engine="openpyxl",
            )

            for _, row in df.iterrows():
                if len(row) <= max_needed_col:
                    continue

                el_cell = str(row[EXCEL_EL_COL]) if pd.notna(row[EXCEL_EL_COL]) else ""
                id_cell = str(row[EXCEL_ID_COL]) if pd.notna(row[EXCEL_ID_COL]) else ""
                model_cell = str(row[EXCEL_MODEL_COL]) if pd.notna(row[EXCEL_MODEL_COL]) else ""

                el_cell = el_cell.strip()
                id_cell = id_cell.strip()
                model_cell = model_cell.strip()

                if not el_cell or not id_cell:
                    continue

                # EL/ELO cell can contain multiple newline-separated values.
                el_list = [
                    el.strip()
                    for el in re.split(r"[\n\r]+", el_cell)
                    if el.strip()
                ]

                for el in el_list:
                    lookup[(group, el, id_cell)] = model_cell

        except Exception as e:
            print(f"Warning: Could not load sheet '{sheet_name}': {e}")

    return lookup


def build_split_groups(markers: List[Tuple[int, str, int]], total_pages: int) -> List[dict]:
    """
    Build split ranges.

    Marker logic:
      - pages before first marker become separate unmarked files
      - marker page continues until next marker
      - if no markers at all, every page becomes separate unmarked file

    Example:
      pages:
        0 no marker
        1 no marker
        2 marker A
        3 no marker

      result:
        0-1 UNMARKED_page_001.pdf
        1-2 UNMARKED_page_002.pdf
        2-4 marker A PDF
    """
    groups = []

    if not markers:
        for page_idx in range(total_pages):
            groups.append({
                "kind": "unmarked",
                "start": page_idx,
                "end": page_idx + 1,
                "title_str": None,
                "group_num": None,
            })

        return groups

    first_marker_page = markers[0][0]

    # Pages before first marker are separate files.
    for page_idx in range(first_marker_page):
        groups.append({
            "kind": "unmarked",
            "start": page_idx,
            "end": page_idx + 1,
            "title_str": None,
            "group_num": None,
        })

    # Each marker owns pages until the next marker.
    for i, (start_idx, title_str, group_num) in enumerate(markers):
        end_idx = markers[i + 1][0] if i + 1 < len(markers) else total_pages

        groups.append({
            "kind": "marked",
            "start": start_idx,
            "end": end_idx,
            "title_str": title_str,
            "group_num": group_num,
        })

    return groups


def write_pdf_range(
    reader: PdfReader,
    start: int,
    end: int,
    out_path: str,
    rotate: bool,
) -> None:
    """
    Write pages start..end-1 into one PDF.
    """
    writer = PdfWriter()

    for page_num in range(start, end):
        page = reader.pages[page_num]

        if rotate:
            page.rotate(180)

        writer.add_page(page)

    with open(out_path, "wb") as f:
        writer.write(f)


def process_pdf(
    input_pdf: str,
    output_dir: str,
    rotate: bool,
    dpi: int,
    lookup: Dict[Tuple[int, str, str], str],
    number: str,
    all_rows: list,
    flagged_details: list,
    seen_combinations: dict,
) -> bool:
    """
    Process one PDF.
    """
    print(f"\n--- Processing: {input_pdf} ---")

    source_output_dir = get_source_output_dir(output_dir, input_pdf)
    print(f"  Output folder: {source_output_dir}")

    try:
        images = convert_from_path(input_pdf, dpi=dpi)
    except Exception as e:
        print(f"Failed to convert PDF: {e}")
        flagged_details.append((input_pdf, [f"Failed to convert PDF: {e}"]))
        return False

    total_pages = len(images)

    if total_pages == 0:
        flagged_details.append((input_pdf, ["PDF has 0 pages"]))
        return False

    if rotate:
        images = [img.rotate(180, expand=True) for img in images]

    markers = []

    for idx, img in enumerate(images):
        print(f"  Page {idx + 1}/{total_pages}...", end="", flush=True)

        text = ocr_image_from_api(img)

        if not text:
            print(" [OCR failed]")
            continue

        title_str, group_num = find_title_and_group(text)

        if title_str and group_num is not None:
            markers.append((idx, title_str, group_num))
            print(f" [found: {title_str}, Grupa {group_num}]")
        else:
            print(" [no marker]")

    reasons = []

    if total_pages == 1:
        reasons.append(f"File has only 1 page, contains {len(markers)} marker(s)")

    if not markers:
        reasons.append("No markers found; every page saved as separate UNMARKED PDF")

    if total_pages > 2 and len(markers) == 1:
        reasons.append(f"File has {total_pages} pages but only 1 marker found")

    if markers and markers[0][0] > 0:
        reasons.append(
            f"{markers[0][0]} page(s) before first marker saved as separate UNMARKED PDF(s)"
        )

    # Internal duplicate check inside the same source PDF.
    seen_inside = set()
    internal_duplicates = []

    for _, title_str, _ in markers:
        if title_str in seen_inside and title_str not in internal_duplicates:
            internal_duplicates.append(title_str)

        seen_inside.add(title_str)

    if internal_duplicates:
        reasons.append(
            "Internal duplicate EL-ID in same file: "
            + ", ".join(f"'{x}'" for x in internal_duplicates)
        )

    # Cross-file duplicate check.
    file_combinations = []

    for _, title_str, group_num in markers:
        if "-" in title_str:
            el_part, id_part = title_str.split("-", 1)
        else:
            el_part, id_part = title_str, ""

        file_combinations.append((group_num, el_part, id_part, title_str))

    cross_dup_details = []

    for group_num, el_part, id_part, full_title in file_combinations:
        key = (group_num, el_part, id_part)

        if key in seen_combinations:
            previous_file = seen_combinations[key]

            cross_dup_details.append(
                f"'{full_title}' G{group_num} already in {os.path.basename(previous_file)}"
            )

    if cross_dup_details:
        reasons.append("Cross-file duplicate: " + ", ".join(cross_dup_details))

    # Add current combinations only if they are not already seen.
    # This preserves the first file as the original.
    for group_num, el_part, id_part, _ in file_combinations:
        key = (group_num, el_part, id_part)

        if key not in seen_combinations:
            seen_combinations[key] = input_pdf

    if reasons:
        flagged_details.append((input_pdf, reasons))

    split_groups = build_split_groups(markers, total_pages)

    try:
        reader = PdfReader(input_pdf)
    except Exception as e:
        flagged_details.append((input_pdf, [f"Failed to open PDF for writing split files: {e}"]))
        return False

    for group_info in split_groups:
        kind = group_info["kind"]
        start = group_info["start"]
        end = group_info["end"]

        if kind == "unmarked":
            out_name = f"UNMARKED_page_{start + 1:03d}.pdf"
            out_path = os.path.join(source_output_dir, out_name)
            out_path = unique_path(out_path)

            write_pdf_range(
                reader=reader,
                start=start,
                end=end,
                out_path=out_path,
                rotate=rotate,
            )

            print(f"Saved unmarked: {out_path} page {start + 1}")
            continue

        title_str = group_info["title_str"]
        group_num = group_info["group_num"]

        if "-" in title_str:
            el_part, id_part = title_str.split("-", 1)
        else:
            el_part, id_part = title_str, ""

        key = (group_num, el_part, id_part)
        model = lookup.get(key, "")

        if key not in lookup:
            print(f"  Warning: No Excel match for G{group_num} EL {el_part} ID {id_part}")
        elif not model:
            print(f"  Warning: Excel match found, but model/Tip opreme is empty for G{group_num} EL {el_part} ID {id_part}")

        all_rows.append((el_part, id_part, model, number))

        safe_title = safe_filename(title_str.replace(" ", "_"), default="EL_ID")
        out_name = f"G{group_num} ELO {safe_title}.pdf"
        out_path = os.path.join(source_output_dir, out_name)
        out_path = unique_path(out_path)

        write_pdf_range(
            reader=reader,
            start=start,
            end=end,
            out_path=out_path,
            rotate=rotate,
        )

        print(f"Saved: {out_path} pages {start + 1}-{end}")

    return True


def main():
    parser = argparse.ArgumentParser()

    parser.add_argument(
        "--group",
        required=True,
        help="Directory containing PDF files",
    )

    parser.add_argument(
        "--output-dir",
        default="out",
        help="Output root directory",
    )

    parser.add_argument(
        "--rotate",
        action="store_true",
        help="Rotate pages 180 degrees",
    )

    parser.add_argument(
        "--dpi",
        type=int,
        default=300,
        help="DPI for conversion",
    )

    parser.add_argument(
        "--number",
        type=str,
        required=True,
        help="Number to add to CSV",
    )

    parser.add_argument(
        "--append",
        action="store_true",
        help="Append to CSV",
    )

    args = parser.parse_args()

    if not os.path.isdir(args.group):
        print(f"Error: Directory '{args.group}' not found.")
        sys.exit(1)

    os.makedirs(args.output_dir, exist_ok=True)

    print(f"Loading Excel data from {EXCEL_PATH}...")
    lookup = load_excel_lookup(EXCEL_PATH)
    print(f"Loaded {len(lookup)} mappings.")

    pdf_files = [
        os.path.join(args.group, f)
        for f in sorted(os.listdir(args.group))
        if f.lower().endswith(".pdf")
    ]

    if not pdf_files:
        print(f"No PDF files in {args.group}")
        sys.exit(1)

    print(f"Found {len(pdf_files)} PDF files.\n")

    all_rows = []
    flagged_details = []
    seen_combinations = {}

    total_requests_before = request_count

    for pdf_file in pdf_files:
        process_pdf(
            input_pdf=pdf_file,
            output_dir=args.output_dir,
            rotate=args.rotate,
            dpi=args.dpi,
            lookup=lookup,
            number=args.number,
            all_rows=all_rows,
            flagged_details=flagged_details,
            seen_combinations=seen_combinations,
        )

    csv_path = os.path.join(args.output_dir, "models.csv")
    mode = "a" if args.append else "w"

    with open(csv_path, mode, newline="", encoding="utf-8") as f:
        writer = csv.writer(f)

        if not args.append:
            writer.writerow(["EL", "ID", "Model", "Number"])

        writer.writerows(all_rows)

    print(f"\nTotal API requests: {request_count - total_requests_before}")
    print(f"CSV written to {csv_path} appended={args.append}")

    if flagged_details:
        print("\n" + "=" * 60)
        print("FLAGGED FILES detailed:")

        for path, reasons in flagged_details:
            print(f"\n  FILE: {os.path.basename(path)}")

            for reason in reasons:
                print(f"     - {reason}")

        print("=" * 60)
    else:
        print("\nNo files flagged.")

    print("Done.")


if __name__ == "__main__":
    main()