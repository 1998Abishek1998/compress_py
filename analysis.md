# compress_py — Project Analysis

_Analyzed 2026-12-10._

## Purpose

Three standalone Python scripts that prepare photo evidence for an IRCC spousal (open work permit) application:

1. Shrink loose photos so they fit IRCC upload limits.
2. Build a chaptered Word photo album from those photos.
3. Shrink a finished `.docx` by re-encoding the images inside it.

No git repo, no tests, no `requirements.txt`. Dependencies live in `venv/` (Python 3.9-era pip 21.2.4): Pillow 11.3.0, python-docx 1.2.0, lxml 6.1.1.

## Layout

| Path | Role |
|------|------|
| `compress.py` (103 lines) | Batch-compress the images in a folder |
| `generate_with_pics.py` (393 lines) | Build `Photo_Album_Filled.docx` from chapter folders |
| `compress_docs.py` (210 lines) | Re-compress the images in `word/media/` of a `.docx` (CLI) |
| `pics/*.jpeg` | 9 sample photos, 1236×1600, about 270–305 KB each |
| `pics/pics/compressed/*.jpg` | Output of `compress.py` |
| `venv/` | Local virtualenv, sitting inside the project |

Generated `.docx` files seen at the start of the analysis (no longer on disk when this was written):
`Photo_Album_Filled.docx` (94 MB), `re.docx` (66 MB), `your_file_compressed.docx` (66 MB).

## Intended pipeline

```
raw photos ──compress.py──▶ compressed/<chapter>/*.jpg
          ──generate_with_pics.py──▶ Photo_Album_Filled.docx (94 MB)
          ──compress_docs.py──▶ smaller .docx (66 MB, about 30% saved)
          ──Word "Save As PDF"──▶ IRCC upload
```

The steps don't connect as configured. `compress.py` writes to `pics/pics/compressed/` with no chapter subfolders. `generate_with_pics.py` reads `./photos/compressed/<chapter>/`, which doesn't exist.

---

## compress.py

Resizes so the longest side is at most 1600 px. Then it saves as JPEG at quality 90 and lowers the quality by 5 until the file is under 400 KB or the quality reaches 40.

### Bugs
- **The output is bigger than the input.** Every sample grew by about 28% (for example `1.jpeg` 288 KB became `1.jpg` 372 KB). The originals are already 1236×1600, so no resize happens. A re-encode at q90 is under 400 KB, so the loop stops right there. Nothing compares the result with the source.
  Fix: if the source is already under `TARGET_KB` and within `MAX_DIMENSION`, copy it as is (or keep whichever file is smaller).
- **Odd output path.** `OUTPUT_DIR = SOURCE_DIR / "pics/compressed"` produces `pics/pics/compressed`. It was probably meant to be `SOURCE_DIR / "compressed"`.
- **Paths depend on the working directory.** `Path("../compress_py/pics")` works only when you run the script from inside `compress_py/`. `generate_with_pics.py` already uses the right pattern: `Path(__file__).resolve().parent`.
- **EXIF orientation is ignored.** Phone photos that rely on the EXIF rotation tag come out sideways, because `convert("RGB")` and the re-save drop the tag. Call `ImageOps.exif_transpose(img)` before resizing.
- **Transparent PNGs get a black background.** `convert("RGB")` on RGBA images turns transparent areas black.
- **The file is written up to 11 times per image.** Each quality step writes to disk. Encoding into an `io.BytesIO` would avoid this; `compress_docs.py` already works that way.

### Minor
- The docstring says `python compress_photos.py`, but the file is `compress.py`.
- It doesn't recurse into subfolders, so it can't produce the chapter layout that `generate_with_pics.py` expects.
- EXIF metadata, including the capture date, is stripped. For relationship evidence the original dates can be worth keeping, so consider passing `exif=` when saving.

## generate_with_pics.py

Builds a blank `Document()`: a title page, then one section per entry in `FOLDER_ORDER`, each with a heading, an intro paragraph, 2×3 photo grids and an outro paragraph.

### Bugs
- **`IMAGES_DIR_RAW = "./photos/compressed"` doesn't exist.** As configured, the script stops with "Folder not found".
- **No captions.** The docstring says each caption is "pre-filled with the photo's filename". `add_caption_cell` only draws borders and adds no text.
- **"6 photos per page" isn't enforced.** There are no page breaks between grids or chapters. Each grid is at least 3 × (1.9 + 0.35) = 6.75 in tall, and with the heading and intro text it often spills across pages, so layout depends on Word's reflow.
- **Images are embedded at full resolution.** A cell shows a photo about 3 in wide, so 1600 px is about 500 DPI. Around 900 px (about 300 DPI) would look the same. **This is the main reason the album is 94 MB.** Resizing before `add_picture` (or setting `compress.py`'s `MAX_DIMENSION` to about 1000) would make `compress_docs.py` unnecessary.
- **Rotated phone photos are a risk.** The aspect ratio is calculated from the raw pixel size. If the EXIF orientation is 90° or 270°, width and height are swapped and the photo appears sideways or squashed.

### Minor
- The docstring mentions "the Photo Album template", but no template is loaded.
- Personal data (full names and the relationship narrative) is hardcoded in the source. That's fine for private use, but avoid committing it to a public repo.
- Chapter key typo: `marrige`. It matches the folder name on disk, so leave it unless you rename both.
- The `else` branch with `[No photos found…]` runs for empty or missing folders. It shows a heading with a placeholder in the final album, which is probably not what you want in a submission. Skipping empty chapters is cleaner.

## compress_docs.py

This is the most solid script. It opens the `.docx` zip, re-encodes `word/media/*` (resize plus JPEG q75, or PNG if the image has alpha, is a GIF, or `--keep-png` is set), and rewrites the `.rels` files and `[Content_Types].xml` entries for any PNG that becomes JPG.

### Bugs and risks
- **It doesn't check that the result is smaller.** An already-optimized JPEG re-encoded at q75 with `progressive=True` can come out bigger. Keep the original bytes when `len(new) >= len(data)`.
- **Renamed files can collide.** If `image1.png` becomes `image1.jpg` while `image1.jpg` already exists, the zip gets duplicate entries and the document may be corrupt. Rare, but there is no guard.
- **References are rewritten with plain substring replacement.** `text.replace("image1.png", "image1.jpg")` is applied to every `.xml` and `.rels` file. Word's `imageN` naming makes a false match unlikely, but a regex anchored on `media/` would be safer.
- **EXIF orientation:** same issue as above.
- **GIF animation is lost.** Only the first frame is kept, saved as PNG.
- **Limited savings (94 MB to 66 MB, about 30%).** The images were already 1600 px, so only the change from q90 to q75 helped. Pass `--max-dim 1000` to get far more.

### Minor
- The docstring says `compress_docx.py`; the file is `compress_docs.py`.
- `shutil` is imported and never used.
- The `elif name.startswith(MEDIA_PREFIX)` branch does the same thing as the `else` read and can be merged.

---

## Cross-cutting issues

- **Duplicate logic.** The resize-and-JPEG code exists in both `compress.py` and `compress_docs.py`, with different defaults (q90 to q40 with a size target, versus a fixed q75). Pick one helper if the scripts ever share a package. For three single-use scripts the duplication is acceptable.
- **Settings are hardcoded.** `compress.py` and `generate_with_pics.py` are configured by editing constants, while `compress_docs.py` uses argparse. That's acceptable for personal scripts, but the defaults are wrong, as described above.
- **No dependency manifest.** Add a two-line `requirements.txt`:
  ```
  Pillow
  python-docx
  ```
- **Housekeeping.** `venv/`, `.DS_Store` and about 230 MB of generated `.docx` files sat next to the source. Add a `.gitignore` before any `git init`.
- **No checks.** No tests or self-checks. The PNG-to-JPG rename in `compress_docs.py` is the riskiest logic, and one small test that runs it on a tiny generated `.docx` and reopens the result with `python-docx` would cover it.

## Highest-value fixes, in order

1. `compress.py`: skip or copy files that are already small enough, so outputs stop growing.
2. `compress.py`: set `MAX_DIMENSION` to about 1000 and fix `OUTPUT_DIR`. This alone should shrink the album to about a third of its size and makes `compress_docs.py` optional.
3. `generate_with_pics.py`: point `IMAGES_DIR_RAW` at the real folder and add a page break after each grid.
4. All three scripts: call `ImageOps.exif_transpose` after opening an image.
5. `compress_docs.py`: keep the original image when the re-encode isn't smaller, and guard against rename collisions.
6. Add `requirements.txt` and `.gitignore`.
