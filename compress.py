"""
Compress every photo in a folder for an IRCC spousal application.

Run this on your own computer, since your photos live locally.
It scans SOURCE_DIR for image files, resizes + compresses each one, and
saves the result into a "compressed" subfolder - original filenames are
kept, so nothing needs to be renamed or mapped by hand.

Setup (run once, in a terminal, in the same folder as this script):

    macOS / Linux:
        python3 -m venv venv
        source venv/bin/activate
        pip install Pillow

    Windows (PowerShell):
        python -m venv venv
        venv\\Scripts\\Activate.ps1
        pip install Pillow

Usage (every time you want to run it):
    1. Activate the venv if it isn't already active:
         macOS/Linux:  source venv/bin/activate
         Windows:      venv\\Scripts\\Activate.ps1
    2. Edit SOURCE_DIR below to point at your photo folder.
    3. Run:  python compress_photos.py
"""

from pathlib import Path
from PIL import Image

# ---- 1. EDIT THIS ------------------------------------------------------

SOURCE_DIR = Path("../compress_py/pics")   # folder with your original photos

# ---- (everything below is derived / rarely needs changing) -------------

OUTPUT_DIR = SOURCE_DIR / "pics/compressed"   # created automatically inside SOURCE_DIR
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp"}

MAX_DIMENSION = 1600     # longest side, in pixels - plenty for review, not print
TARGET_KB = 400          # try to land each file under this
MIN_QUALITY = 40         # floor - won't compress uglier than this

# -------------------------------------------------------------------------

def compress_one(src_path, dst_path):
    img = Image.open(src_path)
    img = img.convert("RGB")

    w, h = img.size
    scale = MAX_DIMENSION / max(w, h)
    if scale < 1:
        img = img.resize((int(w * scale), int(h * scale)), Image.LANCZOS)

    quality = 90
    while quality >= MIN_QUALITY:
        img.save(dst_path, "JPEG", quality=quality, optimize=True)
        if dst_path.stat().st_size / 1024 <= TARGET_KB:
            break
        quality -= 5

    return dst_path.stat().st_size / 1024

def main():
    if not SOURCE_DIR.exists():
        print(f"SOURCE_DIR not found: {SOURCE_DIR.resolve()}")
        print("Edit SOURCE_DIR at the top of this script and try again.")
        return

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    files = sorted(
        f for f in SOURCE_DIR.iterdir()
        if f.is_file() and f.suffix.lower() in IMAGE_EXTENSIONS
    )

    if not files:
        print(f"No image files found in {SOURCE_DIR.resolve()}")
        return

    total_before_kb = 0
    total_after_kb = 0
    print(f"{'File':<28} {'Before (KB)':>12} {'After (KB)':>12}")
    print("-" * 54)

    for src in files:
        # always save as .jpg since we're re-encoding as JPEG
        dst = OUTPUT_DIR / (src.stem + ".jpg")
        before_kb = src.stat().st_size / 1024
        after_kb = compress_one(src, dst)
        total_before_kb += before_kb
        total_after_kb += after_kb
        print(f"{src.name:<28} {before_kb:>12.0f} {after_kb:>12.0f}")

    print("-" * 54)
    print(f"Total before: {total_before_kb / 1024:.2f} MB")
    print(f"Total after:  {total_after_kb / 1024:.2f} MB  ({len(files)} photos)")
    print(f"Saved to: {OUTPUT_DIR.resolve()}")
    print("Check the total against your IRCC upload limit for this document")
    print("slot (usually 2-4 MB - confirm the exact number in your account).")

if __name__ == "__main__":
    main()