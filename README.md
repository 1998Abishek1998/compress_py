# compress_py

Tools to shrink photos and documents and build a photo album, made for IRCC (Canadian immigration) application uploads.

| File | What it does |
|------|--------------|
| `shrink.py` | Shrinks images, `.docx`/`.pptx`/`.xlsx`, PDFs, and any other file |
| `generate_with_pics.py` | Builds a chaptered Word photo album (`Photo_Album_Filled.docx`) from photo folders |
| `test_shrink.py` | Self-check for `shrink.py` |
| `analysis.md` | Project analysis: what was fixed, measurements, known limitations |

## Setup (once)

macOS / Linux:

```bash
cd compress_py
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

Windows (PowerShell):

```powershell
cd compress_py
python -m venv venv
venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Optional extras:

```bash
brew install ghostscript     # PDF compression (Windows: install from ghostscript.com)
pip install pillow-heif      # iPhone .heic photos
```

Each time you open a new terminal, activate the venv again (`source venv/bin/activate`, or `venv\Scripts\Activate.ps1` on Windows).

Check that everything works:

```bash
python test_shrink.py      # prints "all checks passed"
```

---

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
| `--webp` | off | Save standalone photos as WebP. Smaller, but **many portals, including IRCC, don't accept it** |

### What happens to each file type

| Type | Treatment |
|------|-----------|
| `.jpg .jpeg .png .webp .bmp .tif .tiff .gif .heic` | Rotated upright using the phone's orientation info, resized, re-saved as JPEG (PNG if the image has real transparency). The date taken is kept. |
| `.docx .pptx .xlsx` | Every image inside is shrunk the same way. The document still opens normally. |
| `.pdf` | Ghostscript `/ebook` setting (about 150 DPI). Without Ghostscript, the PDF is copied unchanged. |
| `.zip .gz .7z .rar .mp4 .mov .mp3 .m4a` etc. | Already compressed, so copied as-is |
| Anything else | Lossless xz compression, saved as `FILE.xz` (unpack with `xz -d FILE.xz`) |

- **An output file is never bigger than its input.** If shrinking doesn't help, the original is copied unchanged.
- Files are processed in parallel, one per CPU core.
- At the end, a table shows each file's size before and after, plus the total saved.

### Examples

```bash
# Shrink a folder of photos into ./shrunk
python shrink.py photos

# Every photo under 400 KB (typical for upload limits)
python shrink.py photos --target-kb 400

# Shrink an existing Word document's images
python shrink.py Photo_Album_Filled.docx

# Compress a PDF
python shrink.py Photo_Album_Filled.pdf

# Several things at once, custom output folder
python shrink.py photos album.docx scan.pdf -o ready_to_upload
```

### Typical results

| Input | Output |
|-------|--------|
| 12 MP phone photo, 8 MB | About 400–500 KB |
| 40 photos of 12 MP each, 315 MB | 11.4 MB in about 6 s |
| 4-page PDF of photos, 10.8 MB | 0.87 MB |

---

## IRCC photo album workflow

### 1. Organize the photos

Use one folder per chapter:

```
photos/
  start_of_relation/
  office_times/
  dating_period/
  marrige/
  honeymoon/
  with_my_family/
  she_went_away/
  tour/
  mountains/
  video_calls/
  chats/
```

- Prefix filenames with numbers to control their order (`01_first.jpg`, `02_next.jpg`).
- The filename becomes the placeholder caption, so a descriptive name saves editing later.
- Don't put two files with the same name and different extensions (`a.png`, `a.heic`) in one folder. Both would become `a.jpg`, and one would be lost.

### 2. Shrink them

```bash
python shrink.py photos -o photos_small --max-dim 1000 --target-kb 300
```

This creates `photos_small/photos/<chapter>/...`. About 1000 px is plenty for photos printed 3 inches wide; full-size photos would make the album about 90 MB.

### 3. Customize the album text

At the top of `generate_with_pics.py`, edit:

- `APPLICANT_NAME`, `SPOUSE_NAME`
- `FOLDER_ORDER`: the chapter order. It must match the folder names exactly. Remove any chapter that has no photos, or it appears with a "No photos found" note.
- `CHAPTERS`: the title, intro and outro text for each chapter.

`IMAGES_DIR_RAW` already points at `./photos_small/photos`.

### 4. Build the album

```bash
python generate_with_pics.py
```

This creates `Photo_Album_Filled.docx`:

- A title page.
- Each chapter starts on a new page, with its heading and intro text.
- 6 photos per page (2 × 3 grid), each with a placeholder caption.
- The outro text after the last photo of the chapter.

### 5. Finish in Word

1. Open `Photo_Album_Filled.docx`.
2. Replace each placeholder caption with the real one.
3. Check that a chapter's heading, intro and first grid fit on one page. If not, shorten the intro text.
4. File > Save As > PDF.

### 6. Compress the PDF if it's over the limit

```bash
python shrink.py Photo_Album_Filled.pdf
```

The result is in `shrunk/`. Check it against the limit for that document slot in your IRCC account, usually 2–4 MB.

---

## Troubleshooting

| Problem | Fix |
|---------|-----|
| `ModuleNotFoundError: PIL` or `docx` | Activate the venv, then `pip install -r requirements.txt` |
| `Folder not found: .../photos_small/photos` | Run step 2 first, or edit `IMAGES_DIR_RAW` |
| PDF is the same size after `shrink.py` | Ghostscript isn't installed (`brew install ghostscript`), or the PDF's images are already low resolution |
| `.heic` photos are skipped or copied unchanged | `pip install pillow-heif` |
| Error about "bootstrapping phase" when calling `shrink.main()` from your own script | Put your code under `if __name__ == "__main__":` |

## Privacy

`generate_with_pics.py` contains personal names and the relationship story. `.gitignore` keeps photos (`photos/`, `photos_small/`, `shrunk/`) and generated albums (`*.docx`, `*.pdf`) out of git. Keep the repository private anyway.
