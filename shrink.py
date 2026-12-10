#!/usr/bin/env python3
"""
shrink.py - make files as small as possible without visible damage.

    python shrink.py INPUT [INPUT ...] [-o OUTDIR] [options]

INPUT can be files or folders (folders are walked recursively and their
subfolder layout is kept in OUTDIR, default ./shrunk).

What happens per file type:
  images (jpg png webp bmp tif gif heic*)  rotate per EXIF, resize, re-encode
  .docx .pptx .xlsx                        same treatment for every embedded image
  .pdf                                     Ghostscript /ebook (only if `gs` is installed)
  .zip .mp4 .mp3 etc. (already compressed) copied as-is
  anything else                            lossless xz (LZMA preset 9e) -> FILE.xz

Rule for every file: the output is never bigger than the input. If
re-encoding doesn't help, the original bytes are copied unchanged.

Options:
  --max-dim N     longest side in pixels (default 1600)
  --quality Q     JPEG/WebP quality 1-95 (default 80)
  --target-kb N   per-image size cap: lowers quality, then dimensions, to fit
  --webp          save standalone photos as WebP (smaller, but not accepted
                  everywhere, e.g. some government portals). Office files
                  always use JPEG/PNG so Word can open them.

Requires: pip install Pillow     (*heic needs: pip install pillow-heif)
"""

import argparse
import concurrent.futures
import io
import lzma
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from PIL import Image, ImageOps

try:
    import pillow_heif
    pillow_heif.register_heif_opener()
except ImportError:
    pass

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".gif", ".heic", ".heif"}
OFFICE_EXTS = {".docx", ".pptx", ".xlsx"}
# Already compressed: xz would burn CPU for ~0% gain, so copy as-is.
PRECOMPRESSED_EXTS = {".zip", ".gz", ".tgz", ".bz2", ".xz", ".zst", ".7z", ".rar",
                      ".mp4", ".mov", ".mkv", ".webm", ".avi", ".mp3", ".m4a", ".aac", ".ogg", ".flac"}
MEDIA_RE = re.compile(r"^(word|ppt|xl)/media/[^/]+$")
MIME = {"jpg": "image/jpeg", "png": "image/png", "webp": "image/webp"}
MIN_QUALITY = 30


# ---------------------------------------------------------------- images

def _has_alpha(img):
    if img.mode in ("RGBA", "LA", "PA"):
        return img.getchannel("A").getextrema()[0] < 255  # fully opaque PNGs count as no-alpha
    return img.mode == "P" and "transparency" in img.info


def _encode(img, fmt, quality, exif):
    buf = io.BytesIO()
    if fmt == "png":
        img.save(buf, "PNG", optimize=True)
    elif fmt == "webp":
        img.save(buf, "WEBP", quality=quality, method=6, exif=exif)
    else:
        img.save(buf, "JPEG", quality=quality, optimize=True, progressive=True, exif=exif)
    return buf.getvalue()


def shrink_image(data, max_dim, quality, target_kb=None, webp=False):
    """Return (bytes, ext) or None if Pillow can't read it (e.g. WMF/EMF)."""
    try:
        img = Image.open(io.BytesIO(data))
        # JPEG only: decode straight at 1/2, 1/4 or 1/8 scale (never below max_dim).
        # Much faster and less RAM on big photos; LANCZOS still does the final resize.
        w, h = img.size
        k = max(w, h)  # box must keep the aspect ratio, or the short side blocks downscaling
        img.draft("RGB", (-(-w * max_dim // k), -(-h * max_dim // k)))
        img.load()
    except Exception:
        return None

    img = ImageOps.exif_transpose(img)        # bake in rotation, drop the tag
    exif = img.getexif().tobytes()            # keep capture date etc.
    img.thumbnail((max_dim, max_dim), Image.LANCZOS)  # only ever shrinks

    if _has_alpha(img):
        fmt = "webp" if webp else "png"
        img = img.convert("RGBA")
    else:
        fmt = "webp" if webp else "jpg"
        img = img.convert("RGB")

    if fmt == "png" or not target_kb:
        return _encode(img, fmt, quality, exif), fmt

    # Highest quality that fits target_kb; if even MIN_QUALITY doesn't, shrink and retry.
    limit = target_kb * 1024
    for _ in range(8):
        lo, hi, best = MIN_QUALITY, max(quality, MIN_QUALITY), None
        while lo <= hi:
            q = (lo + hi) // 2
            out = _encode(img, fmt, q, exif)
            if len(out) <= limit:
                best, lo = out, q + 1
            else:
                hi = q - 1
        if best:
            return best, fmt
        img = img.resize((max(1, int(img.width * 0.8)), max(1, int(img.height * 0.8))), Image.LANCZOS)
    return out, fmt  # ponytail: gives up after 8 shrinks (~17% of size); fine for photos


# ---------------------------------------------------------------- office

def shrink_office(src, dst, args):
    with zipfile.ZipFile(src) as zin:
        names = zin.namelist()
        taken = set(names)
        media, renamed = {}, {}

        for name in names:
            if not MEDIA_RE.match(name):
                continue
            data = zin.read(name)
            res = shrink_image(data, args.max_dim, args.quality, args.target_kb, webp=False)
            if not res or len(res[0]) >= len(data):
                continue
            new, ext = res
            stem, old_ext = name.rsplit(".", 1) if "." in name else (name, "")
            if old_ext.lower() in (ext, "jpeg" if ext == "jpg" else ext):
                media[name] = new
                continue
            new_name, i = f"{stem}.{ext}", 1
            while new_name in taken:            # don't clobber an existing image1.jpg
                new_name, i = f"{stem}_{i}.{ext}", i + 1
            taken.add(new_name)
            renamed[name] = new_name
            media[new_name] = new

        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zout:
            for info in zin.infolist():
                name = info.filename
                if name in renamed:
                    info = zipfile.ZipInfo(renamed[name], info.date_time)
                    info.compress_type = zipfile.ZIP_DEFLATED
                    zout.writestr(info, media[renamed[name]])
                    continue
                data = media.get(name) or zin.read(name)
                if renamed and name.endswith((".xml", ".rels")):
                    data = _fix_refs(name, data, renamed)
                info.compress_type = zipfile.ZIP_DEFLATED
                zout.writestr(info, data)


def _fix_refs(name, data, renamed):
    text = data.decode("utf-8")
    for old, new in renamed.items():
        old_b, new_b = "media/" + old.rsplit("/", 1)[1], "media/" + new.rsplit("/", 1)[1]
        text = re.sub(re.escape(old_b) + r'(?=["#<])', new_b, text)
    if name == "[Content_Types].xml":
        for new in renamed.values():
            ext = new.rsplit(".", 1)[1]
            text = re.sub(r'(PartName="/' + re.escape(new) + r'"\s+ContentType=")[^"]*', r"\g<1>" + MIME[ext], text)
            if f'Extension="{ext}"' not in text:
                text = text.replace("</Types>", f'<Default Extension="{ext}" ContentType="{MIME[ext]}"/></Types>')
    return text.encode("utf-8")


# ---------------------------------------------------------------- pdf / other

def shrink_pdf(src, dst):
    gs = shutil.which("gs")
    if not gs:
        print("  (install Ghostscript for PDF compression: brew install ghostscript)")
        shutil.copyfile(src, dst)
        return
    subprocess.run([gs, "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.5", "-dPDFSETTINGS=/ebook",
                    "-dNOPAUSE", "-dBATCH", "-dQUIET", f"-sOutputFile={dst}", str(src)], check=True)


def shrink_file(src, dst_dir, args):
    """Returns the output path. Never larger than src."""
    ext = src.suffix.lower()
    with tempfile.TemporaryDirectory() as tmp:
        tmp_out = Path(tmp) / "out"
        if ext in IMAGE_EXTS:
            res = shrink_image(src.read_bytes(), args.max_dim, args.quality, args.target_kb, args.webp)
            if res:
                tmp_out.write_bytes(res[0])
                dst = dst_dir / f"{src.stem}.{res[1]}"
            else:
                dst = dst_dir / src.name
        elif ext in OFFICE_EXTS:
            shrink_office(src, tmp_out, args)
            dst = dst_dir / src.name
        elif ext == ".pdf":
            shrink_pdf(src, tmp_out)
            dst = dst_dir / src.name
        elif ext in PRECOMPRESSED_EXTS:
            dst = dst_dir / src.name           # falls through to the copy below
        else:
            tmp_out.write_bytes(lzma.compress(src.read_bytes(), preset=9 | lzma.PRESET_EXTREME))
            dst = dst_dir / (src.name + ".xz")

        dst_dir.mkdir(parents=True, exist_ok=True)
        if tmp_out.exists() and tmp_out.stat().st_size < src.stat().st_size:
            shutil.move(str(tmp_out), dst)
        else:
            dst = dst_dir / src.name           # no gain: copy original untouched
            shutil.copyfile(src, dst)
    return dst


# ---------------------------------------------------------------- cli

def iter_inputs(paths):
    for p in map(Path, paths):
        if p.is_dir():
            for f in sorted(p.rglob("*")):
                if f.is_file() and not f.name.startswith("."):
                    yield f, p.name / f.parent.relative_to(p)
        elif p.is_file():
            yield p, Path(".")
        else:
            print(f"skip (not found): {p}")


def _work(job):
    """Runs in a worker process. Returns (dst, None) or (None, error message)."""
    src, rel, out_root, args = job
    try:
        return shrink_file(src, out_root / rel, args), None
    except Exception as e:
        return None, str(e)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Shrink images, Office docs, PDFs and anything else.")
    ap.add_argument("inputs", nargs="+")
    ap.add_argument("-o", "--outdir", default="shrunk")
    ap.add_argument("--max-dim", type=int, default=1600)
    ap.add_argument("--quality", type=int, default=80)
    ap.add_argument("--target-kb", type=int)
    ap.add_argument("--webp", action="store_true")
    args = ap.parse_args(argv)

    out_root = Path(args.outdir).resolve()
    before = after = n = 0
    print(f"{'File':<44} {'Before':>10} {'After':>10}")
    jobs = [(src, rel, out_root, args) for src, rel in iter_inputs(args.inputs)
            if out_root not in src.resolve().parents]   # don't re-shrink our own output

    with concurrent.futures.ProcessPoolExecutor() as pool:   # one worker per CPU core
        results = pool.map(_work, jobs)
        for (src, rel, _, _), (dst, err) in zip(jobs, results):
            if err:
                print(f"{src.name:<44} ERROR: {err}")
                continue
            b, a = src.stat().st_size, dst.stat().st_size
            before, after, n = before + b, after + a, n + 1
            print(f"{str(rel / src.name)[-44:]:<44} {b / 1024:>8.0f}KB {a / 1024:>8.0f}KB")

    if n:
        print(f"\n{n} files: {before / 2**20:.2f} MB -> {after / 2**20:.2f} MB "
              f"({100 - after / before * 100:.0f}% smaller)  ->  {out_root}")


if __name__ == "__main__":
    sys.exit(main())
