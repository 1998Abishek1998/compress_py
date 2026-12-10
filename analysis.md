# compress_py — Project Analysis

_Updated 2026-12-10: `shrink.py` added; optimizations 1–6 applied._

## Purpose

Python tools that prepare photo evidence for an IRCC spousal (open work permit) application: shrink photos and documents to fit the upload limits, and build a chaptered Word photo album.

## Current state

| Path | Status | Role |
|------|--------|------|
| `shrink.py` (~250 lines) | **Active** | One tool for images, `.docx`/`.pptx`/`.xlsx`, PDF, and any other file |
| `test_shrink.py` | **Active** | Self-check for `shrink.py`; passes |
| `generate_with_pics.py` (393 lines) | **Active** | Builds `Photo_Album_Filled.docx` from chapter folders |
| `README.md` | **Active** | Setup, usage, and the album workflow |
| `compress.py` | **Replaced** by `shrink.py` | Can be deleted |
| `compress_docs.py` | **Replaced** by `shrink.py` | Can be deleted |
| `venv/` | Ignored by git | Pillow 11.3.0, python-docx 1.2.0, lxml 6.1.1, Python 3.9.6 |

- The project is now a git repo (2 commits). `.gitignore` covers only `/venv`; `.DS_Store` is still untracked.
- The sample photos (`pics/`) and the generated `.docx` files are no longer in the folder.
- There is no `requirements.txt`. The README's `pip install` line covers it for now.

## Pipeline

```
photos/<chapter>/*.jpg
   └─ shrink.py --max-dim 1000 --target-kb 300 ─▶ photos_small/photos/<chapter>/
        └─ generate_with_pics.py (reads photos_small/photos by default) ─▶ Photo_Album_Filled.docx
             └─ Word: Save As PDF ─▶ shrink.py (Ghostscript) ─▶ IRCC upload
```

Before `shrink.py`, the steps didn't connect: the output paths didn't match the input paths, and the album was 94 MB. They connect now: `IMAGES_DIR_RAW` in `generate_with_pics.py` defaults to `./photos_small/photos`, the folder the README's `shrink.py` command produces.

---

## shrink.py

### What it fixed from the old scripts

| Old problem | Where it was | How `shrink.py` handles it |
|-------------|--------------|----------------------------|
| Output bigger than input (+28% on the samples) | `compress.py` | A file is never larger than its input; otherwise the original is copied |
| Odd output path `pics/pics/compressed` | `compress.py` | `-o OUTDIR` that mirrors the input folder layout |
| Path relative to the working directory | `compress.py` | Paths come from the command line |
| Phone photos sideways (EXIF rotation ignored) | all | `ImageOps.exif_transpose` |
| EXIF stripped (capture date lost) | `compress.py` | EXIF kept, minus the rotation tag |
| Transparent PNGs got a black background | `compress.py` | Detects transparency; fully opaque RGBA images go to JPEG, see-through ones stay PNG |
| Up to 11 disk writes per image | `compress.py` | Encodes in memory; binary search on quality (about 4–6 encodes) |
| Re-encoded image could be bigger | `compress_docs.py` | Each embedded image is kept only if it's smaller |
| Renaming a PNG to JPG could clash with an existing file | `compress_docs.py` | Picks a unique name (`image1_1.jpg`) |
| References rewritten by plain substring match | `compress_docs.py` | Regex anchored on `media/` and the closing quote |
| Only handled .docx | `compress_docs.py` | Also .pptx and .xlsx, plus PDF and a lossless fallback |
| Unused import, docstring with the wrong filename | both | Gone |

### Measured

- A 12 MP JPEG (8 MB) became **491 KB in 0.44 s**, or **393 KB in 0.67 s** with `--target-kb 400`. This was on a noise image; real photos compress better.
- Self-check on generated test files: a 13 MB .docx became 182 KB, and a 14.8 MB PNG became 149 KB.
- **Parallel batch:** 40 photos of 12 MP each (315 MB) became 11.4 MB in **6.2 s, compared with 23.2 s on one core** (3.8× faster on 8 cores; JPEG encoding and disk access limit further gains).

### Known limitations

- **Process pool start-up costs about 0.1 s.** That doesn't matter for batches, but any script that imports `shrink.main()` needs an `if __name__ == "__main__":` guard, because macOS and Windows start each worker by re-importing the calling script (`test_shrink.py` has one).
- **Two inputs with the same name and different extensions** (`a.png` and `a.heic` in one folder) both become `a.jpg`, and the last one written wins. This was already true before; with parallel workers, which one survives is now unpredictable.
- **Whole files are read into memory.** Fine for photos and documents, but a multi-GB file sent to the xz fallback would use that much RAM.
- **PDFs need Ghostscript.** It's installed on this Mac. On another machine without it, PDFs are copied unchanged.
- **The `--target-kb` fallback gives up** after 8 shrinks of 20% each (down to about 17% of the original size). That never happens with real photos.
- **The xz fallback is slow at preset 9e** on large text or binary files. Already-compressed formats (`.zip`, `.mp4`, `.mp3` and so on) now skip it.
- **GIF animation** is reduced to the first frame.
- **Lossy PNG is not used.** Opaque PNGs become JPEG, but screenshots with transparency stay lossless PNG, which can still be large.

## generate_with_pics.py (still open)

- **No captions are added**, even though the docstring says they're pre-filled with the filename.
- ~~No page breaks~~ Fixed: one grid per page, each chapter on a new page, and the photo row height lowered to 1.75 in. Not yet checked in Word: the fit is based on the math (heading + intro + grid ≈ 7.5 in, against 9 in usable on Letter or A4).
- **Images are embedded at whatever size they arrive.** It relies on `shrink.py --max-dim 1000` having been run first; otherwise the album goes back to about 90 MB.
- Aspect ratio comes from the raw pixel size, which is fine as long as the input went through `shrink.py` (rotation is baked in).
- Empty chapters still produce a heading plus "[No photos found…]" in the album that gets submitted.
- Personal data (names and the relationship story) is hardcoded. Keep this repo private.

---

## Optimization recommendations

Ranked by value for effort.

### 1. Use about 1000 px for the album — DONE
Photos printed 3 inches wide need about 900 px (300 DPI). At 1600 px, files are about 2.5 times bigger for no visible gain. Run `--max-dim 1000 --target-kb 300` before building the album. Expected result: a roughly 25–35 MB `.docx` instead of 94 MB, and a PDF far smaller again.
*Done:* `generate_with_pics.py` now defaults to `./photos_small/photos`, with a comment showing the exact `shrink.py` command. The README workflow uses the same command.

### 2. Process files in parallel — DONE
Replace the loop in `main()` with `concurrent.futures.ProcessPoolExecutor().map(...)`. On 8 cores, this should be roughly 6× faster on photo folders. It only matters for large batches (more than about 100 photos).
*Done:* `ProcessPoolExecutor` with one worker per core; results print in input order. Measured 3.8× faster (23.2 s to 6.2 s for 40 photos of 12 MP each).

### 3. Skip already-compressed files in the fallback — DONE
Add a set such as `{".zip", ".gz", ".xz", ".7z", ".rar", ".mp4", ".mov", ".mp3", ".m4a", ".jpg"}` that goes straight to the copy step. This avoids burning minutes of xz CPU time to save 0%.
*Done:* `PRECOMPRESSED_EXTS` covers archives (zip, gz, bz2, xz, zst, 7z, rar), video (mp4, mov, mkv, webm, avi) and audio (mp3, m4a, aac, ogg, flac). `.jpg` was left out on purpose: it's an image, so it gets resized rather than copied.

### 4. Install Ghostscript — DONE
`brew install ghostscript`. Word's "Save As PDF" often embeds images at their full size, and `/ebook` (150 DPI) usually cuts a photo PDF by 50–80%. It's the last step before upload, so it's worth having.
*Done:* Ghostscript 10.08.0 installed with Homebrew; `shrink.py` finds `gs` automatically. Measured: a 4-page PDF with 400 DPI photos went from **10.77 MB to 0.87 MB (92% smaller)**, and all pages were intact. PDFs whose images are already at 150 DPI or lower barely shrink, and in that case the never-bigger rule copies the original.

### 5. Downscale in the JPEG decoder — DONE
Call `img.draft("RGB", (max_dim, max_dim))` right after `Image.open`. For JPEGs, libjpeg then decodes at 1/2, 1/4 or 1/8 size directly, which is 2–4× faster on 12 MP and larger photos and uses much less memory. The visible quality is the same, because LANCZOS still does the final resize.
*Done:* the decode box keeps the photo's proportions. A square box would do nothing on landscape photos, because Pillow picks the scale from the shorter side. **Measured gain was smaller than estimated:** 0.57 s to 0.42 s at 1600 px and 0.29 s to 0.21 s at 1000 px (about 25–30%), with identical output. With `--target-kb`, most of the time goes into the repeated JPEG encodes, not the decode.

### 6. Add a page break after each grid — DONE
Call `document.add_page_break()` after each `build_photo_grid`, and lower `PHOTO_ROW_HEIGHT_IN` to about 1.75 so a chapter heading and a grid fit on one page. This gives a predictable layout and a cleaner PDF.
*Done:* a break between grids and before each chapter. Checked on a sample album (3 chapters, 24 photos): 6 page breaks, as expected.

### 7. Add captions (`generate_with_pics.py`, 2 lines)
In `add_caption_cell`, add `cell.paragraphs[0].add_run(img_path.stem)`, centered, at 8 pt. This matches the docstring and saves typing every caption by hand.

### 8. Housekeeping
- Delete `compress.py` and `compress_docs.py`.
- Add `.DS_Store`, `shrunk/` and `*.docx` to `.gitignore`. Generated albums contain personal photos.
- Add a `requirements.txt` containing `Pillow` and `python-docx`.

### Skip these; not worth it for this project
- **mozjpeg** (about 5–10% smaller JPEGs). Only libjpeg-turbo is installed, it would mean shelling out to a separate tool, and the gain is marginal compared with item 1.
- **AVIF/WebP output.** It's already available with `--webp`, but IRCC doesn't accept it.
- **zstd instead of xz.** It's faster but compresses slightly worse, and it's an extra dependency. xz is in the standard library.
- **Lossy PNG (pngquant-style).** Opaque PNGs already become JPEG. Add it only if large transparent screenshots show up.
