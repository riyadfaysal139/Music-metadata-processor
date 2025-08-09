# Import necessary libraries
import pandas as pd
import requests, time, re
from pathlib import Path
from urllib.parse import quote
from tqdm import tqdm

# Import constants and config paths from config.py
from config import (
    CLEANED_XLSX,
    ENRICHED_XLSX,
    ARTWORK_DIR,
    APPLE_SEARCH_URL,
    APPLE_SEARCH_DELAY,
    APPLE_STORE_FRONTS,
)

# Define paths for temporary and failed lookup files
FAILED_LOOKUPS_FILE = ENRICHED_XLSX.parent / "failed_lookups.csv"
TEMP_ENRICHED_FILE = ENRICHED_XLSX.parent / "_temp.xlsx"

# 🔎 ENRICHMENT RULES:
# - If overwrite_existing = True: process all rows
# - If overwrite_existing = False: skip rows already marked as FAILED or TITLE-based enrichment

# Perform Apple Music API search based on title, artist, or album
def search_apple_music(title, artist=None, album=None, deep_search=False):
    def query(cc, q):
        try:
            params = {"term": q, "media": "music", "entity": "musicTrack", "country": cc, "limit": 1}
            r = requests.get(APPLE_SEARCH_URL, params=params, timeout=10)
            if r.status_code == 200:
                results = r.json().get("results", [])
                if results:
                    return results[0]  # Return first result if found
        except Exception as e:
            print(f"⚠️ API error for {q} ({cc}): {e}")
        return None

    # Helper to clean artist string (remove ft., feat., etc.)
    def first_valid_part(s):
        return re.split(r';|,|&|feat\.|ft\.', s, flags=re.IGNORECASE)[0].strip()

    artist_main = first_valid_part(artist) if isinstance(artist, str) and artist.strip() else ""
    album_valid = isinstance(album, str) and album.strip()

    queries = []
    storefronts = APPLE_STORE_FRONTS

    # Build prioritized search queries
    if artist_main:
        for cc in storefronts:
            queries.append((f"{title} {artist_main}", f"title + artist ({cc})", cc))
    elif album_valid and deep_search:
        for cc in storefronts:
            queries.append((f"{title} {album}", f"title + album ({cc})", cc))
    if deep_search:
        for cc in storefronts:
            queries.append((title, f"title only ({cc})", cc))
        if album_valid:
            for cc in storefronts:
                queries.append((f"{title} {album}", f"title + album fallback ({cc})", cc))
        if artist_main:
            for cc in storefronts:
                queries.append((f"{title} {artist_main}", f"title + artist fallback ({cc})", cc))

    # Execute queries in order and return the first successful result
    for q, method, cc in queries:
        result = query(cc, q)
        if result:
            return result, method

    return None, "FAILED"

# Downloads high-res artwork from Apple Music and saves to ARTWORK_DIR
def download_artwork(url, fallback_name, collection_id=None):
    try:
        if not url:
            return ""
        resolutions = ['6000x6000bb.jpg', '3000x3000bb.jpg', '1400x1400bb.jpg', '600x600bb.jpg']
        base_url = re.sub(r'\d+x\d+bb\.jpg', '', url)
        filename = f"{collection_id}.jpg" if collection_id else f"{fallback_name.replace('/', '_')}.jpg"
        filepath = ARTWORK_DIR / filename
        if filepath.exists():
            return filename  # Skip if already downloaded

        for res in resolutions:
            full_url = base_url + res
            try:
                img = requests.get(full_url, timeout=10)
                img.raise_for_status()
                with open(filepath, "wb") as f:
                    f.write(img.content)
                return filename
            except:
                continue  # Try next resolution
        return ""
    except Exception as e:
        print(f"❌ Artwork error for {fallback_name}: {e}")
        return ""

# Main function to enrich metadata using Apple Music API
def enrich_metadata_with_apple(input_file, output_file, overwrite_existing=False, deep_search=False):
    SAVE_EVERY = 10  # Save Excel every 10 processed rows
    ARTWORK_DIR.mkdir(parents=True, exist_ok=True)

    # Load input Excel and normalize column headers
    df_input = pd.read_excel(input_file)
    df_input.columns = df_input.columns.str.strip().str.upper()

    print("📋 Columns in df_input:")
    for col in df_input.columns:
        print("-", col)

    # Show duplicated columns explicitly (if any)
    duplicated_cols = df_input.columns[df_input.columns.duplicated()]
    if not duplicated_cols.empty:
        print("\n⚠️ Duplicate columns found:")
        for col in duplicated_cols:
            print("⚠️", col)
    else:
        print("✅ No duplicate columns detected.")
        time.sleep(5)


    # Resume previous session if temp file exists
    # Check if temp file exists
    if TEMP_ENRICHED_FILE.exists():
        print("⏯️ Resuming from previous session (_temp.xlsx found)...")
        df_existing = pd.read_excel(TEMP_ENRICHED_FILE)
    else:
        df_existing = pd.DataFrame()

    # ✅ If resuming, restore missing fields from CLEANED_XLSX
    if not df_existing.empty:
        # Load original cleaned metadata
        df_cleaned = pd.read_excel(CLEANED_XLSX)
        df_cleaned.columns = df_cleaned.columns.str.strip().str.upper()
        df_existing.columns = df_existing.columns.str.strip().str.upper()

        # Build lookup from cleaned using PATH
        cleaned_dict = df_cleaned.set_index("PATH").to_dict(orient="index")

        # Fields to restore if missing
        restore_columns = ["TITLE", "ARTIST", "ALBUM", "GENRE", "DATE", "BPM", "TRACK", "DISC", "LYRICS", "ENCODER", "COPYRIGHT"]
        restore_count = 0 
        for idx, row in df_existing.iterrows():
            path = row.get("PATH")
            if not isinstance(path, str) or path not in cleaned_dict:
                continue
            cleaned_row = cleaned_dict[path]
            for col in restore_columns:
                if col in df_existing.columns:
                    current_val = row.get(col, "")
                    if pd.isna(current_val) or str(current_val).strip() == "":
                        restored_val = cleaned_row.get(col, "")
                        df_existing.at[idx, col] = restored_val
                        print(f"🔄 Restored '{col}' for {path}: {restored_val}")
            print(f"✅ Total missing cells restored from cleaned data: {restore_count}")

    # Identify new rows to process
    if not df_existing.empty:
        existing_paths = set(df_existing["PATH"].astype(str))
        df_new = df_input[~df_input["PATH"].astype(str).isin(existing_paths)]
        # Ensure all column names are clean and unique
        df_existing.columns = pd.Index(df_existing.columns).str.strip().str.upper()
        df_new.columns = pd.Index(df_new.columns).str.strip().str.upper()
        # Deduplicate columns explicitly (preserve order)
        df_existing = df_existing.loc[:, ~df_existing.columns.duplicated()]
        df_new = df_new.loc[:, ~df_new.columns.duplicated()]
        # 🩹 Restore missing values in df_new from df_cleaned before concat
        df_cleaned_dict = df_cleaned.set_index("PATH").to_dict(orient="index")
        restored_new_count = 0

        for idx, row in df_new.iterrows():
            path = row.get("PATH")
            if not isinstance(path, str) or path not in df_cleaned_dict:
                continue
            cleaned_row = df_cleaned_dict[path]
            for col in df_new.columns:
                current_val = row.get(col, "")
                if (pd.isna(current_val) or str(current_val).strip() == "") and col in cleaned_row:
                    restored_val = cleaned_row[col]
                    if pd.notna(restored_val) and str(restored_val).strip() != "":
                        df_new.at[idx, col] = restored_val
                        restored_new_count += 1
                        print(f"🔄 Restored {col} in df_new for {path}: {restored_val}")

        print(f"🧩 Total values restored in df_new before enrichment: {restored_new_count}")

        # Align columns strictly to those already in temp
        shared_cols = [col for col in df_existing.columns if col in df_new.columns]
        df_new_aligned = df_new[shared_cols]

        print("🔁 Using shared columns for concat:", shared_cols)
        print("📌 df_existing.columns:", list(df_existing.columns))
        print("📌 df_new.columns:", list(df_new.columns))
        print("📌 df_existing.columns.is_unique:", df_existing.columns.is_unique)
        print("📌 df_new.columns.is_unique:", df_new.columns.is_unique)


        # Final concat
        df_combined = pd.concat([df_existing, df_new_aligned], ignore_index=True)

    else:
        df_combined = df_input.copy()

    # Ensure enrichment columns exist
    enrich_cols = [
        'APPLE_TITLE', 'APPLE_ALBUM', 'APPLE_ARTIST', 'APPLE_RELEASE_DATE',
        'APPLE_GENRE', 'ARTWORK_FILE', 'trackId', 'collectionId', 'isrc',
        'trackViewUrl', 'previewUrl', 'artistId', 'QUERY_METHOD'
    ]
    for col in enrich_cols:
        if col not in df_combined.columns:
            df_combined[col] = ""

    failed_log = []
    total_tracks = len(df_combined)
    processed = 0
    skipped = 0

    # Enrich metadata row by row
    for idx, row in tqdm(df_combined.iterrows(), total=total_tracks, desc="Enriching", unit="track"):
        query_method = str(row.get('QUERY_METHOD', '')).strip().upper()
        title = str(row.get("TITLE", "")).strip()
        raw_artist = row.get("ARTIST", "")
        artist = str(raw_artist).strip() if pd.notna(raw_artist) else ""
        album = str(row.get("ALBUM", "")).strip()
        path_value = row.get("PATH", "")

        fallback_name = Path(path_value).stem or title if isinstance(path_value, str) else title

        #print(f"🎵 Processing: {title} — {artist} ({idx + 1}/{total_tracks})")

        # Apply enrichment rules to skip previously failed rows
        if not overwrite_existing and ("FAILED" in query_method or "TITLE" in query_method):
            skipped += 1
            continue

        # Search and enrich metadata
        result, method = search_apple_music(title, artist, album, deep_search=deep_search)
        if result:
            df_combined.at[idx, 'APPLE_TITLE'] = result.get('trackName', '')
            df_combined.at[idx, 'APPLE_ALBUM'] = result.get('collectionName', '')
            df_combined.at[idx, 'APPLE_ARTIST'] = result.get('artistName', '')
            df_combined.at[idx, 'APPLE_RELEASE_DATE'] = result.get('releaseDate', '')[:10]
            df_combined.at[idx, 'APPLE_GENRE'] = result.get('primaryGenreName', '')
            df_combined.at[idx, 'trackId'] = result.get('trackId', '')
            df_combined.at[idx, 'collectionId'] = result.get('collectionId', '')
            df_combined.at[idx, 'isrc'] = result.get('isrc', '')
            df_combined.at[idx, 'trackViewUrl'] = result.get('trackViewUrl', '')
            df_combined.at[idx, 'previewUrl'] = result.get('previewUrl', '')
            df_combined.at[idx, 'artistId'] = result.get('artistId', '')
            df_combined.at[idx, 'QUERY_METHOD'] = method
            df_combined.at[idx, 'ARTWORK_FILE'] = download_artwork(
                result.get("artworkUrl100", ""),
                fallback_name,
                result.get("collectionId")
            )
        else:
            # Mark as failed and log info
            df_combined.at[idx, 'QUERY_METHOD'] = "FAILED"
            failed_log.append({"title": title, "artist": artist, "album": album})

        processed += 1
        df_combined.to_excel(TEMP_ENRICHED_FILE, index=False)  # Save after each row
        if processed % SAVE_EVERY == 0:
            df_combined.to_excel(output_file, index=False)  # Periodic save

        time.sleep(APPLE_SEARCH_DELAY)  # Rate limiting

    # Final save
    df_combined.to_excel(output_file, index=False)
    print(f"✅ Enrichment complete: {output_file.name}")
    print(f"🟢 Processed {processed} tracks.")
    print(f"🟡 Skipped {skipped} tracks based on enrichment rules.")

    # Log failed lookups
    if failed_log:
        pd.DataFrame(failed_log).to_csv(FAILED_LOOKUPS_FILE, index=False)
        print(f"⚠️ Logged {len(failed_log)} failed lookups → {FAILED_LOOKUPS_FILE.name}")

# Wrapper function for running from outside
def run(cleaned_xlsx_path=CLEANED_XLSX, enriched_xlsx_path=ENRICHED_XLSX, update_existing=False, use_deep_search=False, log_callback=print):
    enrich_metadata_with_apple(
        input_file=cleaned_xlsx_path,
        output_file=enriched_xlsx_path,
        overwrite_existing=update_existing,
        deep_search=use_deep_search
    )
