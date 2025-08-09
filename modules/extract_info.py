# modules/extract_info.py

# ------------------------------------------------------------------------------
# 📦 METADATA EXTRACTION MODULE
# ------------------------------------------------------------------------------
# Extracts metadata from all audio/video files in a given folder recursively,
# including title, artist, album, duration, format, and album artwork (optional).
# Saves the results to an Excel spreadsheet.
#
# 🧠 Purpose:
# Automate the collection of structured metadata from large batches of media files
# using ffprobe and optional ffmpeg album art extraction.
#
# 🔍 Features:
# 1. 🗂️ Recursively scans directories for supported audio/video formats.
# 2. 🧾 Extracts metadata using `ffprobe` for all matched files.
# 3. 🖼️ Optionally extracts album artwork using `ffmpeg`.
# 4. 📝 Cleans title names by removing leading track numbers.
# 5. 📊 Saves all metadata fields into a structured Excel report.
# 6. 🚫 Skips hidden/system files and unsupported formats.
#
# 🧩 Inputs:
# - `SOURCE_FOLDER`: Root directory containing audio/video files (from config.py).
# - `EXTRACT_ALBUM_ART`: Boolean toggle for artwork extraction (set to False by default).
#
# 🗃️ Outputs:
# - Excel file named `conversion_report.xlsx` containing one row per media file.
# - Extracted album artworks saved in `AlbumArtworks/` if enabled.
#
# 🧪 CLI Usage:
#   python extract_info.py
#
# ⚙️ Programmatic Usage:
#   from extract_info import run
#   run("path/to/folder", "path/to/output.xlsx")
#
# 📁 Uses constants from `config.py` for SOURCE_FOLDER and DATA_DIR.
#
# ------------------------------------------------------------------------------

import os
import re
import json
import subprocess
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
import multiprocessing
import openpyxl
from openpyxl.styles import Font
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from tqdm import tqdm

from config import SOURCE_FOLDER, DATA_DIR

EXTRACT_ALBUM_ART = False
AUDIO_EXT = ['.mp3', '.wav', '.aac', '.m4a', '.flac', '.opus', '.ogg']
VIDEO_EXT = ['.mp4', '.mkv', '.mov', '.avi']
NUM_WORKERS = multiprocessing.cpu_count()
metadata_records = []

def clean_title(title_or_filename):
    name = Path(title_or_filename).stem
    return re.sub(r'^\s*[\d]{1,3}[\s\-._]*', '', name).strip()

def extract_album_art(input_path, title, artist, output_folder):
    if not EXTRACT_ALBUM_ART:
        return "Skipped"
    clean_name = clean_title(title or input_path.name)
    image_name = f"{(artist or 'Unknown').strip()} - {clean_name}.jpg"
    image_path = Path(output_folder) / image_name
    cmd = ['ffmpeg', '-y', '-i', str(input_path), '-an', '-vcodec', 'copy', str(image_path)]
    subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return "Yes" if image_path.exists() else "No"

def get_metadata(file_path, output_folder):
    cmd = ['ffprobe', '-v', 'error', '-print_format', 'json', '-show_format', '-show_streams', str(file_path)]
    result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    try:
        metadata_json = json.loads(result.stdout)
    except json.JSONDecodeError:
        metadata_json = {}

    tags = metadata_json.get("format", {}).get("tags", {})
    metadata = {
        "path": str(file_path),
        "size_MB": round(os.path.getsize(file_path) / (1024 * 1024), 2),
        "format": Path(file_path).suffix.lower().replace('.', ''),
        "duration": metadata_json.get("format", {}).get("duration", ""),
        "album_art": extract_album_art(file_path, tags.get("title", ""), tags.get("artist", ""), output_folder)
    }
    metadata.update(tags)
    return metadata

def gather_tasks(input_dir):
    tasks = []
    for root, _, files in os.walk(input_dir):
        for file in files:
            if file.startswith('.'):
                continue
            input_path = Path(root) / file
            ext = input_path.suffix.lower()
            if ext in AUDIO_EXT or ext in VIDEO_EXT:
                tasks.append(input_path)
    return tasks

def save_to_excel(records, output_file):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Metadata Dump"

    all_keys = set()
    for rec in records:
        all_keys.update(rec.keys())
    headers = sorted(all_keys)
    ws.append(headers)

    for col in ws.iter_cols(min_row=1, max_row=1):
        for cell in col:
            cell.font = Font(bold=True)

    for rec in records:
        row = []
        for key in headers:
            val = rec.get(key, "")
            if isinstance(val, str):
                val = ILLEGAL_CHARACTERS_RE.sub("", val)
            row.append(val)
        ws.append(row)

    os.makedirs(output_file.parent, exist_ok=True)
    wb.save(output_file)
    print(f"📄 Excel saved: {output_file}")

def main():
    output_file = Path(DATA_DIR) / "conversion_report.xlsx"
    output_folder = Path(DATA_DIR) / "AlbumArtworks"
    input_dir = Path(SOURCE_FOLDER)

    input_paths = gather_tasks(input_dir)
    print(f"🔍 Extracting metadata from {len(input_paths)} files...\n")

    with ThreadPoolExecutor(max_workers=NUM_WORKERS) as executor:
        futures = {executor.submit(get_metadata, path, output_folder): path for path in input_paths}
        for future in tqdm(as_completed(futures), total=len(futures), desc="Processing", unit="file"):
            metadata_records.append(future.result())

    save_to_excel(metadata_records, output_file)

def run(folder_path, output_file):
    global SOURCE_FOLDER, DATA_DIR, metadata_records
    SOURCE_FOLDER = folder_path
    metadata_records = []  # Reset before each run

    output_folder = Path(DATA_DIR) / "AlbumArtworks"
    input_dir = Path(SOURCE_FOLDER)

    input_paths = gather_tasks(input_dir)
    print(f"🔍 Extracting metadata from {len(input_paths)} files...\n")

    with ThreadPoolExecutor(max_workers=NUM_WORKERS) as executor:
        futures = {executor.submit(get_metadata, path, output_folder): path for path in input_paths}
        for future in tqdm(as_completed(futures), total=len(futures), desc="Processing", unit="file"):
            metadata_records.append(future.result())
    
    save_to_excel(metadata_records, Path(output_file))

if __name__ == "__main__":
    main()