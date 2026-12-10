# compress_py

Tools to shrink photos and documents, mainly for IRCC application uploads.

| Script | What it does |
|--------|--------------|
| `shrink.py` | Shrinks images, `.docx`/`.pptx`/`.xlsx`, PDFs, and any other file |
| `generate_with_pics.py` | Builds a chaptered Word photo album (`Photo_Album_Filled.docx`) from photo folders |
| `test_shrink.py` | Self-check for `shrink.py` |

## Setup (once)

macOS / Linux:

```bash
cd compress_py
python3 -m venv venv
source venv/bin/activate
pip install Pillow python-docx
```

Windows (PowerShell):

```powershell
cd compress_py
python -m venv venv
venv\Scripts\Activate.ps1
pip install Pillow python-docx
```

Optional extras:

```bash
brew install ghostscript     # needed for PDF compression (Windows: install from ghostscript.com)
pip install pillow-heif      # needed for iPhone .heic photos
```

Each time you open a new terminal, activate the venv again (`source venv/bin/activate`).

## shrink.py

```bash
python shrink.py INPUT [INPUT ...] [-o OUTDIR] [options]
```

`INPUT` can be one or more files or folders. Folders are scanned recursively, and the subfolder layout is kept in the output. Output goes to `./shrunk` unless you pass `-o`. **Your originals are never modified.**

### Options

| Option | Default | Meaning |
|--------|---------|---------|
| `-o`, `--outdir DIR` | `shrunk` | Where to write the results |
| `--max-dim N` | `1600` | Longest side of each image, in pixels |
| `--quality Q` | `80` | JPEG/WebP quality, 1–95 (higher is better quality and a bigger file) |
| `--target-kb N` | none | Size cap per image. Lowers quality, then dimensions, until each image fits |
| `--webp` | off | Save standalone photos as WebP. Smaller, but **many portals (including IRCC) don't accept it** |

### What happens to each file type

| Type | Treatment |
|------|-----------|
| `.jpg .jpeg .png .webp .bmp .tif .tiff .gif .heic` | Rotated upright using the phone's orientation info, resized, re-saved as JPEG (PNG if the image has real transparency). The date taken is kept. |
| `.docx .pptx .xlsx` | Every image inside is shrunk the same way. The document still opens normally. |
| `.pdf` | Compressed with Ghostscript at the `/ebook` setting (about 150 DPI). Without Ghostscript, the PDF is copied unchanged. |
| `.zip .gz .7z .rar .mp4 .mov .mp3 .m4a` etc. | Already compressed, so copied as-is |
| Anything else | Lossless xz compression, saved as `FILE.xz` (unpack with `xz -d FILE.xz`) |

Safety rule: **an output file is never bigger than its input.** If shrinking doesn't help, the original is copied unchanged.

Files are processed in parallel, one per CPU core, so large folders finish several times faster.

### Examples

```bash
# Shrink a folder of photos into ./shrunk
python shrink.py photos

# Every photo under 400 KB (typical for upload limits)
python shrink.py photos --target-kb 400

# Shrink an existing Word document's images
python shrink.py Photo_Album_Filled.docx

# Several things at once, custom output folder
python shrink.py photos album.docx scan.pdf -o ready_to_upload

# Smallest possible photos for on-screen viewing
python shrink.py photos --max-dim 1000 --quality 70
```

At the end, the script prints a table with each file's size before and after, plus the total saved.

## IRCC photo album workflow

1. Put the photos in one folder per chapter, for example:
   ```
   photos/
     start_of_relation/
     office_times/
     dating_period/
     marrige/
     ...
   ```
   Prefix filenames with numbers to control their order (`01_first.jpg`, `02_next.jpg`).
2. Shrink them. About 1000 px is plenty for photos printed 3 inches wide:
   ```bash
   python shrink.py photos -o photos_small --max-dim 1000 --target-kb 300
   ```
   This creates `photos_small/photos/<chapter>/...`.
3. `generate_with_pics.py` reads `./photos_small/photos` by default, so there's no path to edit. Check `FOLDER_ORDER` and the chapter text, then run:
   ```bash
   python generate_with_pics.py
   ```
4. Open `Photo_Album_Filled.docx`, add captions, then use File > Save As > PDF.
5. If the PDF is still over the upload limit:
   ```bash
   python shrink.py Photo_Album_Filled.pdf
   ```
   This needs Ghostscript. Check the result against the limit for that document slot in your IRCC account (usually 2–4 MB).

## Check that it works

```bash
python test_shrink.py      # prints "all checks passed"
```
