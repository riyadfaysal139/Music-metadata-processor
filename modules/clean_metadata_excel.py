#moules/clean_metadata_excel.py

# ------------------------------------------------------------------------------
# 🧼 CLEAN METADATA EXCEL MODULE
# ------------------------------------------------------------------------------
# Cleans and standardizes raw Excel metadata extracted from audio files.
# Designed to handle messy or inconsistent column names, missing values,
# duplicate entries, and unwanted lyrics content.
#
# 🔍 Features:
# 1. 📊 Auto-detects and merges duplicate columns using known aliases.
# 2. 🏷️ Normalizes column headers (e.g., title, artist, album, etc.) to a clean format.
# 3. 🧹 Deduplicates semicolon-separated fields.
# 4. ⏱️ Converts duration values into mm:ss format.
# 5. 🧠 Fills in missing TITLE using filename if possible.
# 6. 🗑️ Deletes duplicate songs (same TITLE) keeping only the largest (best quality) file.
# 7. 🧾 Preserves and cleans LYRICS unless they contain Hindi (Devanagari) or Arabic script.
# 8. 💾 Saves the cleaned output to a new Excel file.
#
# 🧩 Inputs:
# - `input_excel_path`: Excel file path containing raw metadata (e.g., from extraction module).
#
# 🗃️ Outputs:
# - `output_excel_path`: Cleaned Excel file with standardized columns and deduplicated rows.
#
# 🧪 CLI Usage:
#   python clean_metadata_excel.py
#
# ⚙️ Programmatic Usage:
#   from clean_metadata_excel import run
#   run("raw_metadata.xlsx", "cleaned_metadata.xlsx")
#
# 📁 Uses constants from `config.py` for EXTRACTED_XLSX and CLEANED_XLSX when run directly.
#
# ------------------------------------------------------------------------------
# modules/clean_metadata_excel.py
#moules/clean_metadata_excel.py

# ------------------------------------------------------------------------------
# 🧼 CLEAN METADATA EXCEL MODULE
# ------------------------------------------------------------------------------

import pandas as pd
import re, os
from pathlib import Path
from rapidfuzz import fuzz

from config import (
    EXTRACTED_XLSX,
    CLEANED_XLSX,
    ENRICHED_XLSX,
    ARTWORK_DIR,
    APPLE_SEARCH_URL,
    APPLE_SEARCH_DELAY,
    APPLE_STORE_FRONTS,
)

#EXTRACTED_XLSX = '/Volumes/Mac SD/Study/My codes/Audio RIP copy/audio_metadata_processor/data/conversion_report.xlsx'
#CLEANED_XLSX = '/Volumes/Mac SD/Study/My codes/Audio RIP copy/audio_metadata_processor/data/conversion_report_cleaned.xlsx'
DEBUG = True

# Apple Music-Compatible Tags + Aliases
COLUMN_ALIASES = {
    "title": ["title", "TITLE", "TITLE SORT", "SORT_NAME", "sort_name", "TSO2", "name"],
    "artist": ["artist", "ARTIST", "TSOP", "TPE1"],
    "album": ["album", "ALBUM", "TALB"],
    "album_artist": ["albumartist", "album_artist", "ALBUMARTIST", "ALBUM ARTIST", "TPE2"],
    "genre": ["genre", "GENRE", "TCON"],
    "year": ["year", "YEAR", "TYER", "TDRC", "DATE"],
    "track": ["track", "TRACK", "TRCK"],
    "disc": ["disc", "DISC", "TPOS"],
    "composer": ["composer", "COMPOSER", "TCOM"],
    "lyricist": ["lyricist", "LYRICIST", "TEXT"],
    "lyrics": ["lyrics", "LYRICS", "USLT", "SYLT"],
    "bpm": ["bpm", "BPM", "TBPM"],
    "comment": ["comment", "COMMENT", "COMM"],
    "isrc": ["isrc", "ISRC", "TSRC"],
    "encoded_by": ["encodedby", "encoded_by", "ENCODEDBY", "TENC"],
    "copyright": ["copyright", "COPYRIGHT", "TCOP"],
    "rating": ["rating", "RATING", "RATING WMP", "RATING_WINAMP"],
    "path": ["path", "Path", "LOCATION", "file_path"],
    "size_mb": ["size", "size_mb", "SIZE_MB", "FILESIZE", "SIZE"],
    "duration": ["duration", "DURATION", "LENGTH", "DURATION_MS", "TIME"],
}

APPLE_TAGS = [
    "TITLE", "ARTIST", "ALBUM", "ALBUM_ARTIST", "GENRE", "YEAR", "TRACK", "DISC",
    "COMPOSER", "LYRICIST", "LYRICS", "BPM", "COMMENT", "ISRC",
    "SORT_TITLE", "SORT_ARTIST", "SORT_ALBUM_ARTIST",
    "ENCODED_BY", "COPYRIGHT", "RATING", "PATH", "SIZE_MB", "DURATION"
]

VARIANT_KEYWORDS = [
    "mix", "remix", "lofi", "edit", "acoustic", "cover", "instrumental",
    "slowed", "sped up", "radio edit", "extended", "dub", "karaoke", "live",
    "clean", "explicit", "demo", "version", "soundtrack", "performance", "session"
]

def normalize_title(title):
    title = str(title).lower()
    title = re.sub(r'\(from\s+\"?.+?\"?\)', '', title)
    title = re.sub(r'\(.*?version\)', '', title)
    title = re.sub(r'[\(\)\[\]\"\']', '', title)
    title = re.sub(r'\s+', ' ', title)
    return title.strip()

def normalize_duration(d):
    try:
        m, s = map(int, str(d).strip().split(":"))
        return f"{m}:{s:02}"
    except:
        return ""

def is_variant(title1, title2):
    return any(kw in title1.lower() or kw in title2.lower() for kw in VARIANT_KEYWORDS)

def should_consider_duplicate(t1, t2):
    norm1 = normalize_title(t1)
    norm2 = normalize_title(t2)
    if norm1 == norm2:
        return True
    if not is_variant(t1, t2) and fuzz.ratio(norm1, norm2) > 92:
        return True
    return False

def are_same_duration(d1, d2):
    return normalize_duration(d1) == normalize_duration(d2)

def should_delete_duplicate(row1, row2):
    return should_consider_duplicate(row1['TITLE'], row2['TITLE']) and are_same_duration(row1['DURATION'], row2['DURATION'])

def drop_similar_title_exact_duration_duplicates(df):
    to_drop = set()
    for i in range(len(df)):
        if i in to_drop:
            continue
        for j in range(i + 1, len(df)):
            if j in to_drop:
                continue
            if should_delete_duplicate(df.iloc[i], df.iloc[j]):
                size_i = pd.to_numeric(df.iloc[i].get("SIZE_MB", None), errors='coerce')
                size_j = pd.to_numeric(df.iloc[j].get("SIZE_MB", None), errors='coerce')

                # Prefer to KEEP the one that has lyrics
                lyrics_i = df.iloc[i].get("LYRICS", "").strip()
                lyrics_j = df.iloc[j].get("LYRICS", "").strip()

                has_lyrics_i = bool(lyrics_i)
                has_lyrics_j = bool(lyrics_j)

                if has_lyrics_i and not has_lyrics_j:
                    drop_idx = j
                elif has_lyrics_j and not has_lyrics_i:
                    drop_idx = i
                elif pd.notna(size_i) and pd.notna(size_j):
                    drop_idx = j if size_i >= size_j else i
                else:
                    drop_idx = j  # fallback if size is missing or equal

                drop_path = df.iloc[drop_idx].get("PATH")
                if drop_path and os.path.exists(drop_path):
                    try:
                        os.remove(drop_path)
                        print(f"🗑️ Deleted duplicate: {drop_path}")
                    except Exception as e:
                        print(f"❌ Failed to delete {drop_path}: {e}")
                to_drop.add(drop_idx)
    return df.drop(index=to_drop).reset_index(drop=True)


def join_non_nulls(row_values):
    return '; '.join(
        str(v).strip()
        for v in row_values
        if pd.notnull(v) and str(v).strip().lower() != "nan"
    )

def dedup(value: str) -> str:
    if not isinstance(value, str):
        return value
    parts = [v.strip() for v in value.split(';')]
    unique = list(dict.fromkeys([v for v in parts if v]))
    return '; '.join(unique)

def clean_metadata_excel(input_excel_path, output_excel_path):
    print(f"📥 Reading: {input_excel_path}")
    df_raw = pd.read_excel(input_excel_path)
    df_raw.columns = [col.strip().lower() for col in df_raw.columns]

    # Step 1: Merge duplicate columns
    column_groups = {}
    for col in df_raw.columns:
        base = re.sub(r'\.\d+$', '', col)
        column_groups.setdefault(base, []).append(col)

    df_merged = pd.DataFrame()
    for base, cols in column_groups.items():
        df_merged[base] = df_raw[cols].apply(join_non_nulls, axis=1) if len(cols) > 1 else df_raw[cols[0]]

    if DEBUG:
        print("🧪 Columns in df_merged:", df_merged.columns.tolist())

    # Step 2: Apply alias remapping
    df_final = pd.DataFrame()
    for final_name, aliases in COLUMN_ALIASES.items():
        matched_cols = [col for col in aliases if col in df_merged.columns]
        if matched_cols:
            df_final[final_name.upper()] = df_merged[matched_cols].apply(join_non_nulls, axis=1).apply(dedup)

    if "TITLE" not in df_final.columns:
        raise ValueError("❌ 'TITLE' column is missing in df_final after alias mapping!")

    # Step 3: Clean string values
    for col in df_final.columns:
        df_final[col] = df_final[col].astype(str).str.strip().replace("nan", "")

    # Step 4: Format DURATION
    if "DURATION" in df_final.columns:
        df_final["DURATION"] = df_final["DURATION"].apply(normalize_duration)

    # Step 5: Fill TITLE from PATH if empty
    if "PATH" in df_final.columns:
        def fill_title_if_empty(row):
            return row["TITLE"] or (Path(row["PATH"]).stem if row["PATH"] else "")
        df_final["TITLE"] = df_final.apply(fill_title_if_empty, axis=1)

    # Step 6: Remove leading junk
    df_final["TITLE"] = df_final["TITLE"].str.replace(r"^[\.\s]+", "", regex=True)

    # Step 7: Add missing LYRICS
    if "lyrics" in df_merged.columns and "LYRICS" not in df_final.columns:
        df_final["LYRICS"] = df_merged["lyrics"]

    # Step 8: Remove Hindi/Arabic lyrics
    def contains_hindi_or_arabic(text):
        return isinstance(text, str) and bool(re.search(r"[\u0600-\u06FF\u0900-\u097F]", text))

    if "LYRICS" in df_final.columns:
        df_final["LYRICS"] = df_final["LYRICS"].apply(lambda x: "" if contains_hindi_or_arabic(x) else x)

    # Step 9: Fuzzy + exact duration dedup
    print("🧹 Deduplicating by fuzzy TITLE + exact DURATION...")
    df_final = drop_similar_title_exact_duration_duplicates(df_final)

    # Step 10: Keep only Apple Music tags
    final_cols = [col for col in APPLE_TAGS if col in df_final.columns]
    df_final = df_final[final_cols]

    df_final.to_excel(output_excel_path, index=False)
    print(f"✅ Cleaned metadata saved to: {output_excel_path}")

def main():
    clean_metadata_excel(EXTRACTED_XLSX, CLEANED_XLSX)

def run(input_excel_path, output_excel_path):
    clean_metadata_excel(input_excel_path, output_excel_path)

if __name__ == "__main__":
    main()
