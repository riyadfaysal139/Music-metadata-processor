#modules/finalize_metadata.py

# ------------------------------------------------------------------------------
# 🏁 FINALIZE METADATA MODULE
# ------------------------------------------------------------------------------
# Compares original and enriched metadata using fuzzy matching and finalizes
# the most accurate song details (title, artist, album, genre, date). Flags
# rows that need manual review and creates a dual-sheet Excel output.
#
# 🧠 Purpose:
# Consolidate enriched Apple Music metadata with original metadata while ensuring
# consistency and accuracy for use in downstream tagging or publishing.
#
# 🔍 Features:
# 1. 🧠 Uses fuzzy string matching (via `fuzzywuzzy`) to determine similarity.
# 2. 🧪 Prioritizes enriched (Apple) metadata when a strong match is found.
# 3. ⚖️ Falls back to original metadata when enriched data is missing or mismatched.
# 4. 🚩 Flags rows needing manual review and notes source of enriched fields.
# 5. 📄 Generates Excel with two sheets:
#    - `All Finalized`: contains all songs with finalized metadata.
#    - `Review Needed`: subset of songs requiring manual attention.
#
# 🧩 Inputs:
# - `ENRICHED_XLSX`: Path to Excel with original + Apple-enriched metadata.
#
# 🗃️ Outputs:
# - `FINAL_XLSX`: Excel file with finalized and review-flagged metadata.
#
# 🧪 CLI Usage:
#   python finalize_metadata.py
#
# ⚙️ Programmatic Usage:
#   from finalize_metadata import run
#   run("enriched.xlsx", "finalized.xlsx")
#
# 📁 Uses constants from `config.py` for ENRICHED_XLSX and FINAL_XLSX paths.
#
# ------------------------------------------------------------------------------
import pandas as pd
import re
from fuzzywuzzy import fuzz
from config import ENRICHED_XLSX, FINAL_XLSX

def is_similar(a, b, threshold=85):
    try:
        if pd.isna(a) or pd.isna(b):
            return False
        a_str = str(a).strip().lower()
        b_str = str(b).strip().lower()
        return fuzz.token_set_ratio(a_str, b_str) >= threshold
    except:
        return False

def year_matches_apple(year, apple_date):
    if pd.isna(year) or pd.isna(apple_date):
        return False
    try:
        return str(int(year)).strip() == str(apple_date).strip()[:4]
    except:
        return False

def normalize_artists(s):
    if pd.isna(s) or not isinstance(s, str):
        return set()
    s = re.sub(r"\b(feat\.?|ft\.?|featuring)\b", ",", s, flags=re.IGNORECASE)
    s = s.replace('$', ',').replace('/', ',').replace(';', ',').replace('&', ',')
    return set(x.strip().lower() for x in s.split(',') if x.strip())

def artist_subset_match(original_artists, apple_artists):
    original_set = normalize_artists(original_artists)
    apple_set = normalize_artists(apple_artists)
    return original_set.issubset(apple_set)

def run(input_excel=ENRICHED_XLSX, output_excel=FINAL_XLSX):
    df = pd.read_excel(input_excel)

    df["FINAL_TITLE"] = None
    df["FINAL_ALBUM"] = None
    df["FINAL_ARTIST"] = None
    df["FINAL_GENRE"] = None
    df["FINAL_DATE"] = None
    df["REVIEW_NEEDED"] = False
    df["REVIEW_SOURCE"] = None
    df["USED_APPLE_METADATA"] = False

    for i, row in df.iterrows():
        title, album, artist = row["TITLE"], row["ALBUM"], row["ARTIST"]
        apple_title, apple_album, apple_artist = row["APPLE_TITLE"], row["APPLE_ALBUM"], row["APPLE_ARTIST"]
        genre, apple_genre = row.get("GENRE", ""), row.get("APPLE_GENRE", "")
        date, apple_date = row.get("DATE", ""), row.get("APPLE_RELEASE_DATE", "")

        match_title = is_similar(apple_title, title)
        match_album = is_similar(apple_album, album)
        match_artist = artist_subset_match(artist, apple_artist)

        if match_title and match_album and match_artist:
            df.at[i, "FINAL_TITLE"] = apple_title
            df.at[i, "FINAL_ALBUM"] = apple_album
            df.at[i, "FINAL_ARTIST"] = apple_artist
            df.at[i, "FINAL_GENRE"] = apple_genre or genre
            df.at[i, "FINAL_DATE"] = apple_date or date

        elif match_album and match_artist:
            df.at[i, "FINAL_TITLE"] = apple_title or title
            df.at[i, "FINAL_ALBUM"] = apple_album
            df.at[i, "FINAL_ARTIST"] = apple_artist
            df.at[i, "FINAL_GENRE"] = apple_genre or genre
            df.at[i, "FINAL_DATE"] = apple_date or date

        elif match_title and match_artist:
            df.at[i, "FINAL_TITLE"] = apple_title
            df.at[i, "FINAL_ALBUM"] = apple_album or album
            df.at[i, "FINAL_ARTIST"] = apple_artist
            df.at[i, "FINAL_GENRE"] = apple_genre or genre
            df.at[i, "FINAL_DATE"] = apple_date or date

        elif pd.isna(apple_title) and pd.isna(apple_album):
            df.at[i, "FINAL_TITLE"] = title
            df.at[i, "FINAL_ALBUM"] = album
            df.at[i, "FINAL_ARTIST"] = artist
            df.at[i, "FINAL_GENRE"] = genre
            df.at[i, "FINAL_DATE"] = date

        elif is_similar(apple_title, title) and year_matches_apple(row.get("YEAR", ""), apple_date):
            df.at[i, "FINAL_TITLE"] = apple_title or title
            df.at[i, "FINAL_ALBUM"] = apple_album or album
            df.at[i, "FINAL_ARTIST"] = apple_artist or artist
            df.at[i, "FINAL_GENRE"] = apple_genre or genre
            df.at[i, "FINAL_DATE"] = apple_date
            df.at[i, "USED_APPLE_METADATA"] = True

        else:
            df.at[i, "FINAL_TITLE"] = title
            df.at[i, "FINAL_ALBUM"] = album
            df.at[i, "FINAL_ARTIST"] = artist
            df.at[i, "FINAL_GENRE"] = genre
            df.at[i, "FINAL_DATE"] = date
            df.at[i, "REVIEW_NEEDED"] = True

            used_fields = []
            if pd.notna(apple_title): used_fields.append("TITLE")
            if pd.notna(apple_album): used_fields.append("ALBUM")
            if pd.notna(apple_artist): used_fields.append("ARTIST")
            if pd.notna(apple_genre): used_fields.append("GENRE")
            if pd.notna(apple_date): used_fields.append("DATE")

            df.at[i, "REVIEW_SOURCE"] = (
                "APPLE (" + ", ".join(used_fields) + ")" if used_fields else "ORIGINAL"
            )

        # ✅ Post-check: was Apple data actually used in any final field?
        used_apple = False
        if pd.notna(apple_title) and df.at[i, "FINAL_TITLE"] == apple_title:
            used_apple = True
        elif pd.notna(apple_album) and df.at[i, "FINAL_ALBUM"] == apple_album:
            used_apple = True
        elif pd.notna(apple_artist) and df.at[i, "FINAL_ARTIST"] == apple_artist:
            used_apple = True

        df.at[i, "USED_APPLE_METADATA"] = used_apple

    with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name="All Finalized", index=False)
        df[df["REVIEW_NEEDED"]].to_excel(writer, sheet_name="Review Needed", index=False)

    print(f"✅ Metadata finalized. Output saved to: {output_excel}")

# Optional: CLI support
if __name__ == "__main__":
    run()
