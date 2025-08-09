# ------------------------------------------------------------------------------
# 🎶 FLAC CONVERTER MODULE
# ------------------------------------------------------------------------------
# Converts all audio files in a given folder (recursively) to FLAC format using ffmpeg.
# - Non-FLAC audio formats (e.g., MP3, M4A, WAV, etc.) are converted to FLAC.
# - Existing FLAC files and other non-audio files are copied without changes.
#
# 🔧 Features:
# - Multi-process conversion using all CPU cores (via ProcessPoolExecutor).
# - Preserves folder structure in the output directory.
# - Skips hidden/system files (those starting with '.').
#
# 📂 Input:
# - A source folder containing audio files and other assets.
#
# 📁 Output:
# - All converted and copied files are saved to a sibling folder named `Output_FLAC`.
#
# 📌 Usage:
# - Call `run(folder_path)` to start processing a given directory.
# - Example: `run('/Volumes/Media/Albums')`
#
# 🧰 Dependencies:
# - ffmpeg must be installed and accessible in the system PATH.
# - tqdm (for progress display)
#
# ------------------------------------------------------------------------------

import os
import shutil
from pathlib import Path
from concurrent.futures import ProcessPoolExecutor, as_completed
from tqdm import tqdm
import multiprocessing

AUDIO_EXT = ['.mp3', '.wav', '.aac', '.m4a', '.flac', '.opus', '.ogg']
NUM_WORKERS = multiprocessing.cpu_count()

def convert_file(task):
    input_path, output_path = task
    cmd = [
        "ffmpeg", "-y",
        "-i", str(input_path),
        "-vn", "-acodec", "flac",
        str(output_path)
    ]
    os.system(" ".join(cmd))
    return f"Converted: {input_path.name} -> {output_path.name}"

def copy_other_files(input_path, output_path):
    shutil.copy2(input_path, output_path)

def gather_tasks(input_dir, output_dir):
    convert_tasks = []
    copy_tasks = []

    for root, _, files in os.walk(input_dir):
        for file in files:
            if file.startswith('.'):
                continue
            input_path = Path(root) / file
            rel_path = input_path.relative_to(input_dir)
            output_path = Path(output_dir) / rel_path.with_suffix('.flac')

            if input_path.suffix.lower() in AUDIO_EXT:
                if input_path.suffix.lower() == '.flac':
                    copy_tasks.append((input_path, Path(output_dir) / rel_path))
                else:
                    convert_tasks.append((input_path, output_path))
            else:
                copy_tasks.append((input_path, Path(output_dir) / rel_path))

    return convert_tasks, copy_tasks

def run(folder_path):
    input_dir = Path(folder_path)
    output_dir = input_dir.parent / "Output_FLAC"
    output_dir.mkdir(parents=True, exist_ok=True)

    convert_tasks, copy_tasks = gather_tasks(input_dir, output_dir)

    print(f"📁 Copying {len(copy_tasks)} non-convertible files...")
    for src, dst in copy_tasks:
        dst.parent.mkdir(parents=True, exist_ok=True)
        copy_other_files(src, dst)

    print(f"\n🌀 Converting {len(convert_tasks)} audio files to FLAC...\n")
    with ProcessPoolExecutor(max_workers=NUM_WORKERS) as executor:
        futures = {executor.submit(convert_file, task): task for task in convert_tasks}
        for future in tqdm(as_completed(futures), total=len(futures), desc="Converting"):
            print(future.result())

    print(f"\n✅ Conversion complete. Output saved to: {output_dir}")