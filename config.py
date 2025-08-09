
# 📁 CONFIGURATION FILE: config.py
# ------------------------------------------------------------------------------
# This file defines all global paths and constants used across the Audio RIP project.
# It centralizes directory structures, filenames, and API settings to keep the code clean.

# 📌 Directory Structure:
# - PROJECT_ROOT: Root of the project folder.
# - DATA_DIR: Folder where all intermediate and final Excel files are saved.
# - ARTWORK_DIR: Folder to store downloaded album artwork images.

# 📌 Default Source Folder:
# - SOURCE_FOLDER: Location of your input audio files.
#   Update this path to point to your music library before running the pipeline.

# 📌 Input/Output Excel Files:
# - EXTRACTED_XLSX: Raw metadata extracted from audio files.
# - CLEANED_XLSX: Cleaned version of metadata, prepared for enrichment.
# - ENRICHED_XLSX: Enriched metadata with Apple Music info.
# - FINAL_XLSX: Fully finalized metadata, ready to be written back to audio.

# 🔄 Dynamic Config Update:
# - update_source_folder_in_config(): Helper function to programmatically update
#   the SOURCE_FOLDER in this config file (used by UI or CLI tools).

# 🍎 Apple Music Enrichment Settings:
# - APPLE_CACHE_JSON: JSON cache to store album artwork and metadata by collectionId.
# - APPLE_STORE_FRONTS: List of Apple storefronts to search (in = India, us = USA).
# - APPLE_SEARCH_URL: Apple Music search endpoint.
# - APPLE_SEARCH_DELAY: Delay between API queries to avoid rate-limiting.
# ------------------------------------------------------------------------------

from pathlib import Path

# Base directories
PROJECT_ROOT = Path(__file__).parent
DATA_DIR = PROJECT_ROOT / "data"
ARTWORK_DIR = DATA_DIR / "AlbumArtworks"

# Default source folder (you can change this)
SOURCE_FOLDER = '/Volumes/TK MEDIA/Media/Entertainment/Music/Hindi draft'

APPLE_CACHE_JSON = DATA_DIR / "apple_artwork_cache.json"

def update_source_folder_in_config(new_path: str):
    config_path = Path(__file__).parent / "config.py"
    with open(config_path, "r") as f:
        lines = f.readlines()

    for i, line in enumerate(lines):
        if line.startswith("SOURCE_FOLDER"):
            lines[i] = f'SOURCE_FOLDER = "{new_path}"\n'
            break

    with open(config_path, "w") as f:
        f.writelines(lines)

# Input/Output files
EXTRACTED_XLSX = DATA_DIR / "conversion_report.xlsx"
CLEANED_XLSX = DATA_DIR / "conversion_report_cleaned.xlsx"
ENRICHED_XLSX = DATA_DIR / "conversion_report_cleaned_enriched.xlsx"
FINAL_XLSX = DATA_DIR / "finalized_metadata_combined.xlsx"

# Apple Music
APPLE_STORE_FRONTS = ["in","us"]
APPLE_SEARCH_URL = "https://itunes.apple.com/search"
APPLE_SEARCH_DELAY = 0.3  # seconds