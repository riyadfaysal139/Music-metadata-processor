# 🖥️ AUDIO METADATA PROCESSOR – MAIN UI
# ------------------------------------------------------------------------------
# This Streamlit app provides a full pipeline to process, clean, enrich, and embed
# metadata into audio files using multiple steps:
#
# 1. Convert files to FLAC or ALAC formats.
# 2. Extract raw metadata and write to Excel.
# 3. Clean and standardize the extracted metadata.
# 4. Enrich the metadata by querying Apple Music (title, album, artwork, genre, etc.).
# 5. Finalize metadata for tagging.
# 6. Write finalized metadata (and artwork) back to the audio files.
#
# 📁 Folder Selector:
# - Lets the user pick the root folder containing input audio files.
# - Automatically updates SOURCE_FOLDER in config.py when changed via UI.

# 📋 File Viewer:
# - Shows list of detected audio files (paged).
# - Helps verify whether the correct folder and files are selected.

# ✅ Module Runner:
# - Each processing step can be toggled on/off.
# - A master "Run Selected Steps" button triggers only the checked steps.

# 🔄 Enrichment Options:
# - `Overwrite`: If enabled, re-queries Apple Music for already enriched rows.
# - `Deep Search`: Enables fallback query strategies for hard-to-match tracks.

# 🧠 Metadata Writing Options:
# - `Artwork Only`: Updates only album artwork, leaving other fields unchanged.
# - `Save In Place`: Saves the updated files over originals instead of a new folder.

# ℹ️ Note:
# - This UI relies on utility modules defined in `/modules/`.
# - Configurations and paths are managed centrally in `config.py`.
# ------------------------------------------------------------------------------from pathlib import Path
import streamlit as st
from pathlib import Path
from config import SOURCE_FOLDER, EXTRACTED_XLSX, CLEANED_XLSX, ENRICHED_XLSX, FINAL_XLSX
from modules import (
    convert_to_flac,
    convert_to_alac,
    extract_info,
    clean_metadata_excel,
    enrich_with_apple_music,
    finalize_metadata,
    write_metadata_to_audio
)

def run():
    st.set_page_config(page_title="Audio Metadata Processor", layout="wide")

    st.markdown("""
    <style>
        .block-container { padding: 2rem 3rem; }
        .stButton > button {
            background-color: #ffffff;
            color: #111;
            border: 1px solid #ddd;
            padding: 0.5rem 1rem;
            border-radius: 8px;
            font-weight: 500;
            transition: all 0.2s ease-in-out;
        }
        .stButton > button:hover {
            background-color: #eee;
            border-color: #ccc;
        }
        .file-name {
            font-size: 0.9rem;
            padding: 0.2rem 0.5rem;
            background-color: #fff;
            border: 1px solid #e0e0e0;
            border-radius: 6px;
            margin-bottom: 4px;
            color: #333;
        }
    </style>
    """, unsafe_allow_html=True)

    st.title("🎧 Audio Metadata Processor")

    st.markdown("#### 🎯 Select Source Folder")
    default_path = str(SOURCE_FOLDER)
    folder_input = st.text_input("Audio folder path", default_path)

    if folder_input != default_path:
        with open("config.py", "r") as f:
            lines = f.readlines()
        with open("config.py", "w") as f:
            for line in lines:
                if line.startswith("SOURCE_FOLDER"):
                    f.write(f'SOURCE_FOLDER = r"{folder_input}"\n')
                else:
                    f.write(line)
        st.success("✅ SOURCE_FOLDER updated. Please restart app to apply changes.")

    folder_path = Path(folder_input)

    audio_files = sorted([
        f for f in folder_path.glob("**/*")
        if f.suffix.lower() in [".mp3", ".wav", ".m4a", ".flac"]
        and not f.name.startswith(".")
        and not f.name.startswith("._")
    ])

    st.markdown(f"🎵 **{len(audio_files)} audio files found.**")

    if "show_files" not in st.session_state:
        st.session_state.show_files = False

    if st.button("📂 Show Files"):
        st.session_state.show_files = not st.session_state.show_files

    if "file_page" not in st.session_state:
        st.session_state.file_page = 0

    files_per_page = 5
    total_pages = (len(audio_files) - 1) // files_per_page + 1

    if st.session_state.show_files:
        start = st.session_state.file_page * files_per_page
        end = start + files_per_page
        subset = audio_files[start:end]

        st.markdown(f"##### Showing files {start + 1} to {min(end, len(audio_files))}")
        for idx, f in enumerate(subset, start=start + 1):
            st.markdown(f"<div class='file-name'>{idx}. {f.name}</div>", unsafe_allow_html=True)

        col1, col2, col3 = st.columns([1, 5, 1])
        with col1:
            if st.button("←", key="prev_page") and st.session_state.file_page > 0:
                st.session_state.file_page -= 1
                st.rerun()
        with col3:
            if st.button("→", key="next_page") and end < len(audio_files):
                st.session_state.file_page += 1
                st.rerun()

    st.markdown("#### ✅ Select Steps to Run")
    run_convert = st.checkbox("1. Convert to FLAC", value=False)
    run_convert_to_alac = st.checkbox("2. Convert to ALAC", value=False)
    run_extract = st.checkbox("3. Extract Info to Excel", value=False)
    run_clean = st.checkbox("4. Clean Metadata", value=False)
    run_enrich = st.checkbox("5. Enrich with Apple Music", value=False)
    run_finalize = st.checkbox("6. Finalize Metadata", value=False)
    run_write_tags = st.checkbox("7. Write Metadata to Audio Files", value=False)

    update_existing = False
    use_deep_search = False
    if run_enrich:
        update_existing = st.checkbox("🔁 Overwrite already enriched songs?", value=False)
        use_deep_search = st.checkbox("🧠 Enable Deep Search (fallback strategies)", value=False)

    artwork_only = False
    save_in_place = False
    convert_to_alac_flag = False  # Declare ahead

    if run_write_tags:
        artwork_only = st.checkbox("🎨 Update Album Artwork Only (skip title, artist, etc.)", value=False)
        save_in_place = st.checkbox("💾 Save In Place (overwrite original file)", value=False)

        if not save_in_place:
            convert_to_alac_flag = st.checkbox("🎚️ Convert to ALAC (M4A) in output instead of copying original format", value=False)

    if st.button("🚀 Run Selected Steps"):
        if run_convert:
            convert_to_flac.run(folder_path)
        if run_convert_to_alac:
            convert_to_alac.alac_convert_run(folder_path)  # ✅ updated call
        if run_extract:
            extract_info.run(folder_path, EXTRACTED_XLSX)
        if run_clean:
            clean_metadata_excel.run(EXTRACTED_XLSX, CLEANED_XLSX)
        if run_enrich:
            enrich_with_apple_music.run(
                CLEANED_XLSX,
                ENRICHED_XLSX,
                update_existing=update_existing,
                use_deep_search=use_deep_search
            )
        if run_finalize:
            finalize_metadata.run(ENRICHED_XLSX, FINAL_XLSX)
        if run_write_tags:
            st.info("⏳ Writing metadata to files...")
            write_metadata_to_audio.run(
                log_callback=lambda msg: st.write(msg),
                artwork_only=artwork_only,
                save_in_place=save_in_place,
                source_folder=folder_path,
                convert_to_alac=convert_to_alac_flag
            )
        st.success("🎉 Processing complete!")

# -------------------- ENTRY POINT --------------------
if __name__ == "__main__":
    run()
