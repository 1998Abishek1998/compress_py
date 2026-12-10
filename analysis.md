# compress_py — Final Project Analysis

_Status: **complete** (2026-12-10). All planned work is done; the self-check passes._

## Purpose

Python tools that prepare photo evidence for an IRCC spousal (open work permit) application:

1. Shrink photos, Word/PowerPoint/Excel files and PDFs to fit the upload limits.
2. Build a chaptered Word photo album from folders of photos.

## Final structure

| File | Lines | Role |
|------|------:|------|
| `shrink.py` | 280 | Compresses images, `.docx`/`.pptx`/`.xlsx`, PDF, and any other file |
| `generate_with_pics.py` | 401 | Builds `Photo_Album_Filled.docx` from chapter folders |
| `test_shrink.py` | 58 | Self-check for `shrink.py` (prints `all checks passed`) |
| `requirements.txt` | 2 | `Pillow`, `python-docx` |
| `README.md` | | Setup, usage and the album workflow |
| `.gitignore` | | Keeps `venv/`, photos, albums (`*.docx`, `*.pdf`) and `.DS_Store` out of git |

Environment: Python 3.9.6, Pillow 11.3.0, python-docx 1.2.0, Ghostscript 10.08.0 (installed with Homebrew).

## Pipeline

```
photos/<chapter>/*.jpg
  └─ python shrink.py photos -o photos_small --max-dim 1000 --target-kb 300
       └─ photos_small/photos/<chapter>/*.jpg
            └─ python generate_with_pics.py
                 └─ Photo_Album_Filled.docx ── Word: Save As PDF
                      └─ python shrink.py Photo_Album_Filled.pdf ──▶ IRCC upload
```

Each step's default output folder is the next step's default input, so no paths need editing.

---

## Where the project started

There were three scripts: `compress.py` for loose photos, `compress_docs.py` for the images inside a `.docx`, and `generate_with_pics.py` for the album. Problems found:

| Problem | Impact |
|---------|--------|
| `compress.py` made photos **bigger** (+28% on the samples) | The opposite of its purpose |
| Output went to `pics/pics/compressed`, and paths depended on the working directory | Confusing, and broke when run from another folder |
| EXIF rotation ignored in every script | Phone photos could appear sideways |
| Transparent PNGs got a black background; capture dates were stripped | Lost image content and metadata |
| `compress_docs.py` could make an image bigger, and could clash on renamed files | A bigger, or even corrupt, `.docx` |
| `generate_with_pics.py` read a folder that didn't exist | The pipeline didn't connect |
| Photos embedded at 1600 px for a 3-inch print size | **A 94 MB album**; `compress_docs.py` only got it down to 66 MB |
| No captions despite the docstring; no page breaks | Manual work and an unpredictable layout |
| No git ignore rules, no requirements file, a duplicated compression helper | Risk of committing personal photos |

## What was done

1. **Replaced `compress.py` and `compress_docs.py` with `shrink.py`.** One tool covers every file type and fixes every bug above:
   - Never outputs a file bigger than its input.
   - Rotation baked in, EXIF kept, transparency detected.
   - Office files: images re-encoded, renamed safely, references updated.
   - Folder layout mirrored in the output.
2. **Album at 1000 px.** The workflow and the default path are set for it. Expected album size: roughly 25–35 MB instead of 94 MB.
3. **Parallel processing**, one worker per CPU core.
4. **Already-compressed files skipped:** archives, video and audio are copied instead of going through the slow xz step.
5. **Ghostscript installed**, so PDF compression works.
6. **Faster JPEG decoding:** photos are decoded directly at a reduced scale.
7. **Album layout:** one 6-photo grid per page, each chapter on a new page, and a placeholder caption (the filename) under each photo.
8. **Housekeeping:**
   - Deleted the old scripts; they're still in git history.
   - Added `.gitignore` rules for personal content.
   - Added `requirements.txt`.
   - Wrote a full README.

## Measured results

| Test | Before | After | Notes |
|------|--------|-------|-------|
| One 12 MP JPEG | 8 MB | 491 KB in 0.42 s | 393 KB with `--target-kb 400` |
| 40 photos of 12 MP each | 315 MB | 11.4 MB | **6.2 s parallel, compared with 23.2 s on one core** (3.8×) |
| JPEG reduced-scale decode | 0.57 s | 0.42 s per photo | About 25–30% faster with identical output, less than the 2–4× estimated |
| `.docx` with a large PNG | 13 MB | 182 KB | Still opens in python-docx |
| 4-page PDF, 400 DPI photos | 10.77 MB | 0.87 MB | 92% smaller; all pages intact |
| Album page breaks | — | 6 of 6 where expected | Sample: 3 chapters, 24 photos |

Test images were generated, partly random noise, so real photos should compress at least as well.

## Known limitations

None of these block the IRCC workflow.

- **Album layout hasn't been checked visually.** Whether a heading, its intro and a full 6-photo grid fit on one page is based on the math (about 7.5 in against 9 in usable). Check one page in Word before exporting.
- **Name clashes:** `a.png` and `a.heic` in the same folder both become `a.jpg`, and with parallel workers it's unpredictable which one survives. Give files unique names.
- **Empty chapters** still appear in the album with "[No photos found in this folder yet.]". Remove the folder name from `FOLDER_ORDER`, or add photos.
- **The album depends on pre-shrunk photos.** If `generate_with_pics.py` is pointed at full-size photos, the album goes back to about 90 MB.
- **Ghostscript is needed for PDFs.** It's installed here. On another machine without it, PDFs are copied unchanged.
- **Importing `shrink.main()` from another script** requires an `if __name__ == "__main__":` guard, because of how worker processes start on macOS and Windows.
- **Whole files are read into memory.** Fine for photos and documents, but not for multi-GB files.
- **GIF animation** is reduced to the first frame, and **transparent PNGs** stay lossless, so they can stay large.
- **Personal data** (names and the relationship story) is hardcoded in `generate_with_pics.py`. Keep the repo private.

## Considered and not done

| Idea | Why not |
|------|---------|
| mozjpeg | Only 5–10% smaller JPEGs, and it needs an external tool. Using 1000 px gives far more. |
| AVIF/WebP output | WebP is available with `--webp`, but IRCC doesn't accept it |
| zstd instead of xz | Faster, but compresses slightly worse and adds a dependency; xz is in the standard library |
| Lossy PNG (pngquant) | Opaque PNGs already become JPEG; worth it only for large transparent screenshots |

## If the project is ever reopened

These are low priority; none are needed for the IRCC submission.

1. Make output names unique when inputs clash (`a.jpg`, `a_1.jpg`).
2. Skip empty chapters in `generate_with_pics.py` instead of printing a placeholder.
3. Move the names and chapter text into a separate `album.json`, so the script holds no personal data.
