# =============================================================================
# Audio Metadata Tagging Script
# =============================================================================
#
# This script automatically updates metadata (tags) and embeds album artwork
# into audio files using information from an Excel spreadsheet.
#
# Supported audio formats:
# - .mp3
# - .m4a (AAC or ALAC)
# - .mp4 (audio or video in MP4 container)
# - .flac
# - .alac (treated as .m4a internally)
#
# -----------------------------------------------------------------------------
# Functionality Overview
# -----------------------------------------------------------------------------
#
# 1. Reads from Excel:
#    - Loads metadata from 'final_metadata.xlsx'
#    - Each row maps to one audio file
#    - Fields include: title, artist, album, genre, release date, track, disc,
#      BPM, lyrics, ISRC, and artwork file name
#
# 2. Cleans and parses fields:
#    - Removes slashes, non-breaking spaces, and trims whitespace
#    - Parses track like "01; 1.0" → (1, 0) or (1, total)
#    - Splits artist field by `;`, `,`, `&`, `feat.`, or `ft.` into list
#    - Keeps full date for MP4/FLAC, and only year for MP3
#
# 3. Applies metadata:
#    - Standard tags applied per format:
#        title, artist, album_artist, album, genre, release_date,
#        track, disc, lyrics, bpm, isrc, encoded_by, copyright
#    - Apple-specific custom tags for MP4/M4A:
#        trackId, collectionId, artistId (as custom atoms)
#    - Uses correct tagging classes:
#        - MP3 → ID3
#        - M4A/MP4/ALAC → MP4 atoms
#        - FLAC → Vorbis Comments
#
# 4. Embeds album artwork:
#    - Looks for image file in 'artworks/' folder using ARTWORK_FILE column
#    - Supports JPEG (can be extended for PNG)
#    - Tags used:
#        - MP3: APIC
#        - M4A/MP4: covr
#        - FLAC: Picture block
#
# 5. Performance:
#    - Uses ThreadPoolExecutor to process files in parallel
#    - Shows real-time progress bar using tqdm
#
# 6. Output control:
#    - SAVE_IN_PLACE = True: edits original file
#    - SAVE_IN_PLACE = False: saves copy in 'updated_' folder
#    - ARTWORK_ONLY = True: only embeds cover image, skips other tags
#
# -----------------------------------------------------------------------------
# Usage:
# - Prepare your spreadsheet as 'final_metadata.xlsx'
# - Place cover images in the 'artworks/' folder
# - Run the script: `python audio_metadata_tagger.py`
#
# Great for organizing Apple Music libraries, Plex servers, archival, or cleanup.
# =============================================================================

# write_metadata_to_audio.py
import os
import re
import shutil
import pandas as pd
from mutagen.mp3 import MP3
from mutagen.id3 import ID3
from mutagen.id3 import TIT2, TPE1, TPE2, TALB, TCON, TDRC, USLT, TRCK, TPOS, TBPM, TSRC, TENC, TCOP, APIC
from mutagen.flac import FLAC, Picture
from mutagen.mp4 import MP4, MP4Cover
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
from config import FINAL_XLSX, ARTWORK_DIR
# ========== CONFIG ==========
EXCEL_FILE = FINAL_XLSX
ARTWORK_DIR = '/Volumes/Mac SD/Study/My codes/Audio RIP copy/audio_metadata_processor/data/AlbumArtworks'
SUPPORTED_EXTENSIONS = [".mp3", ".m4a", ".mp4", ".flac", ".alac", ".opus"]
MAX_WORKERS = 8
ARTWORK_ONLY = False
SAVE_IN_PLACE = False
# ============================

TAG_MAP = {
    "mp3": {
        "title": "TIT2", "artist": "TPE1", "album_artist": "TPE2", "album": "TALB",
        "genre": "TCON", "release_date": "TDRC", "lyrics": "USLT", "disc": "TPOS",
        "track": "TRCK", "bpm": "TBPM", "isrc": "TSRC", "encoded_by": "TENC", "copyright": "TCOP",
    },
    "mp4": {
        "title": "\xa9nam", "artist": "\xa9ART", "album_artist": "aART", "album": "\xa9alb",
        "genre": "\xa9gen", "release_date": "\xa9day", "lyrics": "\xa9lyr", "disc": "disk",
        "track": "trkn", "bpm": "tmpo", "isrc": "\xa9isr", "encoded_by": "\xa9enc", "copyright": "cprt",
        "track_id": "----:com.apple.iTunes:trkn_id",
        "collection_id": "----:com.apple.iTunes:plID",
        "artist_id": "----:com.apple.iTunes:atID",
    },
    "flac": {
        "title": "title", "artist": "artist", "album_artist": "albumartist", "album": "album",
        "genre": "genre", "release_date": "date", "lyrics": "lyrics", "disc": "discnumber",
        "track": "tracknumber", "bpm": "bpm", "isrc": "isrc", "encoded_by": "encoded_by", "copyright": "copyright"
    }
}

def clean_string(value):
    if pd.isna(value): return None
    return str(value).strip().replace("\\", "-").replace("/", "-")

import unicodedata

def clean_path(p):
    if pd.isna(p): return None
    p = str(p).strip().replace("\u00A0", " ")
    return unicodedata.normalize("NFC", p)


def parse_artist_field(artist_str):
    if pd.isna(artist_str): return None
    parts = re.split(r'\s*(?:;|,|&|ft\.|feat\.)\s*', str(artist_str))
    return [p.strip() for p in parts if p.strip()]

def parse_numeric_field(value):
    if pd.isna(value): return None
    try:
        value = str(value).split(";")[0].strip()
        return int(float(value))
    except:
        return None

def parse_track_tuple(track_str):
    if pd.isna(track_str): return None
    parts = str(track_str).split(";")
    try:
        track = int(float(parts[0].strip()))
        total = int(float(parts[1].strip())) if len(parts) > 1 else 0
        return (track, total)
    except:
        return None

def parse_metadata_row(row):
    return {
        "title": clean_string(row.get("FINAL_TITLE")),
        "artist": parse_artist_field(row.get("FINAL_ARTIST")),
        "album_artist": parse_artist_field(row.get("ALBUM_ARTIST")),
        "album": clean_string(row.get("FINAL_ALBUM")),
        "release_date": clean_string(row.get("FINAL_DATE")),
        "genre": clean_string(row.get("FINAL_GENRE")),
        "lyrics": clean_string(row.get("LYRICS")),
        "bpm": parse_numeric_field(row.get("BPM")),
        "isrc": clean_string(row.get("ISRC") or row.get("isrc")),
        "encoded_by": clean_string(row.get("ENCODED_BY")),
        "copyright": clean_string(row.get("COPYRIGHT")),
        "track_id": clean_string(row.get("trackId")),
        "collection_id": clean_string(row.get("collectionId")),
        "artist_id": clean_string(row.get("artistId")),
    }

def apply_metadata_tags(file_path, metadata, artwork_path=None):
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".mp3":
        return tag_mp3(file_path, metadata, artwork_path)
    elif ext in [".m4a", ".mp4", ".alac"]:
        return tag_mp4(file_path, metadata, artwork_path)
    elif ext == ".flac":
        return tag_flac(file_path, metadata, artwork_path)
    elif ext == ".opus":
        # Tagging opus is not supported via mutagen, return success after conversion
        return f"✅ OPUS converted: {os.path.basename(file_path)}"
    else:
        return f"❌ Unsupported format: {file_path}"


def tag_mp3(file_path, metadata, artwork_path):
    audio = MP3(file_path, ID3=ID3)
    if audio.tags is None: audio.add_tags()
    tags = audio.tags
    for key, tag in TAG_MAP["mp3"].items():
        value = metadata.get(key)
        if not value: continue
        if key == "lyrics":
            tags.add(USLT(encoding=3, lang='eng', desc='desc', text=value))
        else:
            tags[tag] = eval(f"{tag}(encoding=3, text=value)")
    if artwork_path and os.path.isfile(artwork_path):
        with open(artwork_path, "rb") as img:
            tags["APIC"] = APIC(encoding=3, mime="image/jpeg", type=3, desc="Cover", data=img.read())
    audio.save()
    return f"✅ MP3 tagged: {os.path.basename(file_path)}"

def tag_mp4(file_path, metadata, artwork_path):
    audio = MP4(file_path)

    print(f"🧩 Tagging: {os.path.basename(file_path)}")
    
    for key, tag in TAG_MAP["mp4"].items():
        value = metadata.get(key)
        print(f"➡️  Processing key: {key}, tag: {tag}, value: {value}")
        
        if not value:
            print(f"⏭️  Skipped key '{key}' — value is empty or None.")
            continue

        try:
            if tag.startswith("----:"):
                name = tag.split(":")[-1]
                audio[f"----:com.apple.iTunes:{name}"] = [str(value).encode("utf-8")]
            elif tag in ["trkn", "disk"]:
                if isinstance(value, tuple):
                    audio[tag] = [value]
                    print(f"✅ Set {tag}: {value}")
                else:
                    print(f"⚠️  Invalid tuple for {tag}: {value}")
            elif tag == "tmpo":
                audio[tag] = [int(value)]
                print(f"✅ Set BPM (tmpo): {value}")
            elif tag in ["©ART", "aART"]:
                audio[tag] = value if isinstance(value, list) else [value]
                print(f"✅ Set list tag {tag}: {value}")
            else:
                audio[tag] = value
                print(f"✅ Set {tag}: {value}")
        except Exception as e:
            print(f"❌ Error setting tag '{tag}' → {e}")

    if artwork_path and os.path.isfile(artwork_path):
        with open(artwork_path, "rb") as img:
            audio["covr"] = [MP4Cover(img.read(), imageformat=MP4Cover.FORMAT_JPEG)]
            print(f"🖼️  Added cover artwork from {artwork_path}")

    audio.save()
    print(f"💾 Saved: {os.path.basename(file_path)}\n")
    return f"✅ MP4 tagged: {os.path.basename(file_path)}"


def tag_flac(file_path, metadata, artwork_path):
    audio = FLAC(file_path)
    for key, tag in TAG_MAP["flac"].items():
        value = metadata.get(key)
        if value:
            audio[tag] = value if isinstance(value, list) else str(value)
    if artwork_path and os.path.isfile(artwork_path):
        with open(artwork_path, "rb") as img:
            pic = Picture()
            pic.data = img.read()
            pic.type = 3
            pic.mime = "image/jpeg"
            pic.desc = "Cover"
            audio.clear_pictures()
            audio.add_picture(pic)
    audio.save()
    return f"✅ FLAC tagged: {os.path.basename(file_path)}"

def process_row(idx, row, source_folder, convert_to_alac):
    try:
        file_path = clean_path(row.get("PATH"))
        if not file_path or not os.path.isfile(file_path):
            return f"❌ Row {idx}: File not found → {file_path}"

        ext = os.path.splitext(file_path)[1].lower()
        if ext not in SUPPORTED_EXTENSIONS:
            return f"⚠️ Row {idx}: Unsupported format → {file_path}"

        metadata = parse_metadata_row(row)
        artwork_file = row.get("ARTWORK_FILE")
        artwork_path = os.path.join(ARTWORK_DIR, artwork_file) if pd.notna(artwork_file) else None
        if artwork_path and not os.path.isfile(artwork_path):
            artwork_path = None

        if SAVE_IN_PLACE:
            output_path = file_path
        else:
            from pathlib import Path
            file_path = Path(file_path)
            source_folder = Path(source_folder)
            rel_path = file_path.relative_to(source_folder)
            output_root = source_folder.parent / f"{source_folder.name}_enriched"

            # Set output path with new extension if converting to ALAC
            output_path = output_root / rel_path
            if convert_to_alac:
                output_path = output_path.with_suffix(".m4a")

            output_path.parent.mkdir(parents=True, exist_ok=True)

            # ✅ Skip if enriched file already exists and not overwriting
            if not SAVE_IN_PLACE and output_path.exists():
                return f"⏭️ Row {idx}: Skipped → {output_path.name} already exists"


            if convert_to_alac:
                # Convert using ffmpeg
                if shutil.which("ffmpeg") is None:
                    return f"❌ Row {idx}: FFmpeg not found in PATH"
                import subprocess

                cmd = [
                    "ffmpeg", "-y",
                    "-i", str(file_path),
                    "-map", "0:a",
                    "-c:a", "alac",
                    str(output_path)
                ]

                result = subprocess.run(cmd, capture_output=True, text=True)

                if result.returncode != 0:
                    return (
                        f"❌ Row {idx}: FFmpeg conversion failed → {file_path}\n"
                        f"⤷ stderr:\n{result.stderr.strip()}"
                    )
            else:
                shutil.copy2(file_path, output_path)

        # ✅ Only apply tags if supported format
        if output_path.suffix.lower() in [".mp3", ".m4a", ".mp4", ".flac", ".alac"]:
            result = apply_metadata_tags(
                output_path,
                metadata if not ARTWORK_ONLY else {},
                artwork_path
            )
        else:
            result = f"✅ Converted (no tagging applied): {os.path.basename(output_path)}"

        return f"{result} → {output_path}"

    except Exception as e:
        return f"⚠️ Row {idx}: Error → {e}"



def main():
    df = pd.read_excel(EXCEL_FILE)
    df["PATH"] = df["PATH"].apply(clean_path)
    print(f"🔍 Loaded {len(df)} rows. Starting tagging...\n")

    results = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = [executor.submit(process_row, idx, row) for idx, row in df.iterrows()]
        for future in tqdm(as_completed(futures), total=len(futures), desc="Tagging"):
            results.append(future.result())

    for line in results:
        print(line)

def run(log_callback=print, artwork_only=False, save_in_place=False, source_folder=None, convert_to_alac=False):
    global ARTWORK_ONLY, SAVE_IN_PLACE
    ARTWORK_ONLY = artwork_only
    SAVE_IN_PLACE = save_in_place

    if not SAVE_IN_PLACE and source_folder is None:
        raise ValueError("When SAVE_IN_PLACE=False, source_folder is required.")

    df = pd.read_excel(EXCEL_FILE)
    df["PATH"] = df["PATH"].apply(clean_path)
    log_callback(f"🔍 Loaded {len(df)} rows. Starting tagging...\n")

    results = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = [
            executor.submit(process_row, idx, row, source_folder, convert_to_alac)
            for idx, row in df.iterrows()
        ]
        for future in tqdm(as_completed(futures), total=len(futures), desc="Tagging"):
            result = future.result()
            results.append(result)
            log_callback(result)

    log_callback("\n✅ Tagging complete.")


# For CLI usage
if __name__ == "__main__":
    run()
