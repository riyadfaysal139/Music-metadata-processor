# modules/convert_to_alac.py

import os
import re
import json
import subprocess
import threading
import traceback
from pathlib import Path
from shutil import copy2
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
from essentia.standard import MonoLoader, RhythmExtractor2013, PercivalBpmEstimator
from mutagen.mp4 import MP4
from filelock import FileLock
import pandas as pd
import time

# === GLOBAL CONFIG ===
AUDIO_EXT = ['.mp3', '.wav', '.aac', '.m4a', '.flac', '.opus', '.ogg']
MISC_EXT = ['.jpg', '.png', '.pdf', '.cue', '.log', '.txt']
NUM_WORKERS = min(threading.active_count() * 2, 4)  # Increased cautiously

def parse_artist_field(artist_str):
    if not artist_str or pd.isna(artist_str):
        return ['Unknown Artist']
    # Normalize separators (e.g., &, and, ft, feat, vs, x)
    artist_str = re.sub(r'\s*(?:&|and|vs\.?|x|ft\.?|feat\.?|with)\s*', ',', artist_str, flags=re.IGNORECASE)
    # Split on commas, semicolons, slashes
    parts = re.split(r'\s*(?:,|;|/)\s*', artist_str, flags=re.IGNORECASE)
    # Clean and filter parts, excluding common metadata keywords
    artists = [p.strip() for p in parts if p.strip() and not re.match(
        r'^(by|from|-.*|\(.*\)|_.*|official.*|video.*|music.*|bengali.*|original.*|lyrical.*|unplugged.*|title.*|soundtrack.*|dose.*|band.*)$',
        p, re.IGNORECASE)]
    return artists if artists else ['Unknown Artist']

def get_audio_duration(file_path):
    try:
        result = subprocess.run(
            ['ffprobe', '-v', 'error', '-show_entries', 'format=duration',
             '-of', 'default=noprint_wrappers=1:nokey=1', str(file_path)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
        )
        if result.returncode != 0:
            print(f"❌ ffprobe duration failed for {file_path}: {result.stderr}")
            return 0
        return float(result.stdout.strip())
    except Exception as e:
        print(f"❌ ffprobe duration exception for {file_path}: {e}")
        return 0

def retry(func, args=(), retries=5, delay=1):
    for attempt in range(retries):
        try:
            result = func(*args)
            if not result.startswith("❌"):
                return result
        except Exception as e:
            print(f"❌ Retry {attempt + 1}/{retries} failed for {args[0]}: {e}\n{traceback.format_exc()}")
        time.sleep(delay)
    return f"❌ Skipped after {retries} retries: {args[0]}"

def calculate_bpm(file_path, cache_file="bpm_cache.json"):
    cache = {}
    lock = FileLock(f"{cache_file}.lock")
    
    try:
        with lock:
            if Path(cache_file).exists():
                try:
                    with open(cache_file, 'r') as f:
                        cache = json.load(f)
                except json.JSONDecodeError as e:
                    print(f"❌ Corrupted BPM cache file {cache_file}: {e}. Resetting cache.")
                    cache = {}
                    Path(cache_file).unlink(missing_ok=True)
    except Exception as e:
        print(f"❌ Failed to access BPM cache: {e}")
        cache = {}

    file_key = str(file_path)
    if file_key in cache and cache[file_key] > 0:
        return cache[file_key]

    try:
        if not Path(file_path).exists():
            print(f"❌ File does not exist: {file_path}")
            return None

        result = subprocess.run(
            ['ffprobe', '-v', 'error', '-show_format', '-show_streams', str(file_path)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
        )
        if result.returncode != 0:
            print(f"❌ Invalid audio file: {file_path}\n{result.stderr}")
            return None

        duration = get_audio_duration(file_path)
        if duration < 5:
            print(f"❌ Skipping BPM for {file_path}: Duration {duration}s is too short")
            return None

        loader = MonoLoader(filename=str(file_path), sampleRate=8000)
        audio = loader()[:8000 * 5]  # Use first 5 seconds
        rhythm_extractor = RhythmExtractor2013(method="multifeature")
        bpm, _, _, _, _ = rhythm_extractor(audio)
        bpm = round(bpm, 2)
        
        if bpm == 0:
            print(f"❌ RhythmExtractor2013 failed for {file_path}, trying PercivalBpmEstimator")
            percival = PercivalBpmEstimator()
            bpm = round(percival(audio), 2)
        
        if bpm > 0:
            try:
                with lock:
                    cache[file_key] = bpm
                    with open(cache_file, 'w') as f:
                        json.dump(cache, f, indent=2)
            except Exception as e:
                print(f"❌ Failed to write BPM cache for {file_path}: {e}")
        
        return bpm
    except Exception as e:
        print(f"❌ BPM detection failed for {file_path}: {e}\n{traceback.format_exc()}")
        return None

def is_alac(input_path):
    try:
        result = subprocess.run(
            ['ffprobe', '-v', 'error', '-select_streams', 'a:0',
             '-show_entries', 'stream=codec_name', '-of', 'default=noprint_wrappers=1:nokey=1',
             str(input_path)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
        )
        if result.returncode != 0:
            print(f"❌ ffprobe failed for {input_path}: {result.stderr}")
            return False
        codec = result.stdout.strip()
        return codec.lower() == 'alac'
    except Exception as e:
        print(f"❌ ffprobe exception for {input_path}: {e}")
        return False

def convert_file(task):
    input_path, output_path = task
    try:
        if not Path(input_path).exists():
            return f"❌ Input file does not exist: {input_path}"
        if output_path.exists():
            return f"⚠️ Skipped (already exists): {output_path}"
        
        result = subprocess.run(
            ['ffprobe', '-v', 'error', '-show_format', '-show_streams', str(input_path)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
        )
        if result.returncode != 0:
            return f"❌ Invalid input file: {input_path}\n{result.stderr}"
        
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        command = [
            'ffmpeg', '-y',
            '-i', str(input_path),
            '-map', '0',
            '-map_metadata', '0',
            '-c:a', 'alac',
            '-c:v', 'copy',
            str(output_path)
        ]
        result = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        if result.returncode != 0:
            return f"❌ Conversion failed for {input_path}: {result.stderr}"
        
        validate = subprocess.run(
            ['ffprobe', '-v', 'error', '-show_format', '-show_streams', str(output_path)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
        )
        if validate.returncode != 0:
            return f"❌ Invalid output file: {output_path}\n{validate.stderr}"
        return f"✅ Converted: {input_path} to {output_path}"
    except Exception as e:
        return f"❌ Exception in {input_path}: {e}\n{traceback.format_exc()}"

def tag_file(output_path, input_path, skip_bpm=False):
    print(f"📌 Tagging converted file: {output_path}")
    try:
        if not Path(output_path).exists():
            print(f"❌ File does not exist: {output_path}")
            return f"❌ Skipped (file not found): {output_path}"

        result = subprocess.run(
            ['ffprobe', '-v', 'error', '-show_format', '-show_streams', str(output_path)],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
        )
        if result.returncode != 0:
            print(f"❌ Skipping invalid converted file: {output_path}\n{result.stderr}")
            return f"❌ Skipped (invalid file): {output_path}"

        if output_path.suffix.lower() != '.m4a':
            print(f"❌ Skipping non-MP4 file: {output_path}")
            return f"❌ Skipped (non-MP4 file): {output_path}"

        try:
            audio = MP4(output_path)
        except Exception as e:
            print(f"❌ Mutagen load failed for {output_path}: {e}\n{traceback.format_exc()}")
            return f"❌ Skipped (mutagen load error): {output_path}"

        modified = False

        if not skip_bpm:
            bpm = calculate_bpm(output_path, cache_file="bpm_cache.json")
            if bpm and audio.get("tmpo") != [int(round(bpm))]:
                audio["tmpo"] = [int(round(bpm))]
                modified = True

        print(audio.get("©nam"))

        raw_artists = audio.get("©ART", "")
        if isinstance(raw_artists, list):
            raw_artists = ', '.join(raw_artists)
        artists = parse_artist_field(raw_artists) or parse_artist_field(
            input_path.stem.split(" - ")[0] if " - " in input_path.stem else output_path.stem
        )
        if audio.get("©ART") != artists:
            audio["©ART"] = artists
            audio["aART"] = artists
            modified = True

        if modified:
            try:
                audio.save()
            except Exception as e:
                print(f"❌ Mutagen save failed for {output_path}: {e}\n{traceback.format_exc()}")
                return f"❌ Skipped (mutagen save error): {output_path}"
        return f"🎵 Tagged with BPM={bpm if not skip_bpm else 'skipped'}, ARTISTS={artists}: {output_path}"
    except Exception as e:
        print(f"❌ Tagging failed for {output_path}: {e}\n{traceback.format_exc()}")
        return f"❌ Skipped (tagging error): {output_path}"

def copy_other_files(input_path, output_path):
    try:
        if output_path.exists():
            return
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        copy2(input_path, output_path)
        print(f"📄 Copied: {input_path} to {output_path}")
    except Exception as e:
        print(f"❌ Failed to copy: {input_path} → {e}")

def sanitize_rel_path(rel_path):
    parts = list(rel_path.parts)
    filename = parts[-1]
    filename = filename.lstrip('._')
    filename = re.sub(r'[“”"\'\\\/?*:<>\|,]', '', filename)
    filename = re.sub(r'\s+', ' ', filename).strip()
    filename = filename.replace('–', '-').replace('—', '-').replace('…', '...')
    parts[-1] = filename
    return Path(*parts)

def gather_tasks(input_dir, output_dir):
    convert_tasks = []
    copy_tasks = []
    for root, _, files in os.walk(input_dir):
        for file in files:
            if file.startswith('.') or file.startswith('._') or file in ('.DS_Store', '.Spotlight-V100', 'Thumbs.db'):
                continue
            input_path = Path(root) / file
            rel_path = input_path.relative_to(input_dir)
            sanitized_path = sanitize_rel_path(rel_path)
            ext = input_path.suffix.lower()
            output_path = Path(output_dir) / sanitized_path
            if ext in AUDIO_EXT:
                output_file = sanitized_path.with_suffix('.m4a')
                output_path = Path(output_dir) / output_file
                convert_tasks.append((input_path, output_path))
            elif ext in ['.jpg', '.jpeg', '.png', '.webp', '.lrc']:
                copy_tasks.append((input_path, output_path))
    return convert_tasks, copy_tasks

def process_all(skip_bpm=False, log_callback=None):
    def log(msg):
        print(msg)
        if log_callback:
            log_callback(msg)

    start_time = time.time()
    stats = {'converted': 0, 'skipped': 0, 'failed': 0, 'tagged': 0}

    convert_tasks, copy_tasks = gather_tasks(Path(SOURCE_FOLDER), Path(OUTPUT_FOLDER))

    log(f"📁 Copying {len(copy_tasks)} non-media files...")
    with ThreadPoolExecutor(max_workers=NUM_WORKERS) as executor:
        list(tqdm(executor.map(lambda args: copy_other_files(*args), copy_tasks), total=len(copy_tasks), desc="Copying"))

    log(f"\n🚀 Converting {len(convert_tasks)} audio files using {NUM_WORKERS} threads...\n")
    converted = []
    with ThreadPoolExecutor(max_workers=NUM_WORKERS) as executor:
        first_batch = convert_tasks[:10]
        for result in tqdm(executor.map(convert_file, first_batch), total=len(first_batch), desc="Converting first 10"):
            log(result)
            if result.startswith("✅"):
                stats['converted'] += 1
                converted.append(first_batch[len(converted)])
            elif result.startswith("⚠️"):
                stats['skipped'] += 1
                converted.append(first_batch[len(converted)])
            else:
                stats['failed'] += 1

        log(f"\n🎯 Tagging first 10 converted files in {OUTPUT_FOLDER}...\n")
        with ThreadPoolExecutor(max_workers=NUM_WORKERS) as tag_executor:
            for result in tqdm(tag_executor.map(lambda args: retry(tag_file, args=(args[1], args[0], skip_bpm)), converted), total=len(converted), desc="Tagging first 10"):
                log(result)
                if result.startswith("🎵"):
                    stats['tagged'] += 1
                else:
                    stats['failed'] += 1

        remaining_tasks = convert_tasks[10:]
        futures = [executor.submit(convert_file, task) for task in remaining_tasks]
        for future in tqdm(as_completed(futures), total=len(remaining_tasks), desc="Converting remaining"):
            result = future.result()
            log(result)
            if result.startswith("✅"):
                stats['converted'] += 1
                task = remaining_tasks[len(converted) - 10]
                converted.append(task)
                with ThreadPoolExecutor(max_workers=1) as tag_executor:
                    tag_result = tag_executor.submit(lambda args: retry(tag_file, args=(args[1], args[0], skip_bpm)), task).result()
                    log(tag_result)
                    if tag_result.startswith("🎵"):
                        stats['tagged'] += 1
                    else:
                        stats['failed'] += 1
            elif result.startswith("⚠️"):
                stats['skipped'] += 1
                task = remaining_tasks[len(converted) - 10]
                converted.append(task)
                with ThreadPoolExecutor(max_workers=1) as tag_executor:
                    tag_result = tag_executor.submit(lambda args: retry(tag_file, args=(args[1], args[0], skip_bpm)), task).result()
                    log(tag_result)
                    if tag_result.startswith("🎵"):
                        stats['tagged'] += 1
                    else:
                        stats['failed'] += 1
            else:
                stats['failed'] += 1

    total_time = time.time() - start_time
    log(f"\n✅ Done. ALAC files saved to:\n{OUTPUT_FOLDER}")
    log(f"\n📊 Summary:")
    log(f"Total files processed: {len(convert_tasks)}")
    log(f"Converted: {stats['converted']}")
    log(f"Tagged: {stats['tagged']}")
    log(f"Skipped: {stats['skipped']}")
    log(f"Failed: {stats['failed']}")
    log(f"Total time: {total_time:.2f} seconds")
    log(f"Average tagging time per file: {(total_time / stats['tagged']):.3f} seconds" if stats['tagged'] > 0 else "No files tagged")

def alac_convert_run(source_folder, skip_bpm=False, log_callback=None):
    global SOURCE_FOLDER, OUTPUT_FOLDER
    SOURCE_FOLDER = str(source_folder)
    OUTPUT_FOLDER = SOURCE_FOLDER + "_ALAC"
    process_all(skip_bpm=skip_bpm, log_callback=log_callback)

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("source_folder", help="Path to source folder containing audio files")
    parser.add_argument("--skip-bpm", action="store_true", help="Skip BPM calculation")
    args = parser.parse_args()
    alac_convert_run(args.source_folder, skip_bpm=args.skip_bpm)