#!/usr/bin/env python3
"""
compress_docx.py — Shrink a .docx file by recompressing/resizing the images
inside it (word/media/*). A .docx is just a zip archive, so this rebuilds
the zip with smaller images and everything else left untouched.

Usage:
    python compress_docx.py input.docx output.docx
    python compress_docx.py input.docx output.docx --max-dim 1600 --quality 75
    python compress_docx.py input.docx output.docx --keep-png

Requires: Pillow
    pip install Pillow

What it does:
  - Walks every image in word/media/
  - Resizes it so its longest side is at most --max-dim pixels (default 1600,
    which is already well beyond what a printed page or screen needs)
  - Re-encodes PNG/BMP/TIFF as JPEG at --quality (default 75) UNLESS the
    image has transparency (alpha channel) or you pass --keep-png, in which
    case it re-saves as an optimized PNG instead
  - Re-encodes existing JPEGs at --quality too (most Word-inserted photos
    are already huge, unedited camera/screenshot JPEGs)
  - Leaves document.xml, styles, relationships, etc. completely untouched
    (aside from a couple of relationship entries only when converting
    a PNG's extension to .jpg — see note below)

Notes:
  - If a PNG is converted to JPEG, the file extension inside the archive
    changes from .png to .jpg. The script updates the matching entries in
    [Content_Types].xml and any .rels files that reference it, so the
    document still opens correctly and images still display.
  - This does NOT touch embedded fonts, OLE objects, or other binary blobs
    in word/embeddings/ — only files under word/media/.
  - Always keep your original file until you've confirmed the shrunk
    version opens correctly and looks right.
"""

import argparse
import io
import os
import re
import shutil
import sys
import zipfile

try:
    from PIL import Image
except ImportError:
    sys.exit("Pillow is required. Install it with: pip install Pillow")

MEDIA_PREFIX = "word/media/"


def human_mb(num_bytes: int) -> str:
    return f"{num_bytes / (1024 * 1024):.2f} MB"


def process_image(data: bytes, max_dim: int, quality: int, keep_png: bool):
    """
    Returns (new_bytes, new_ext) or (None, None) if the image couldn't be
    processed (e.g. unsupported format like WMF/EMF) — in which case the
    original bytes should be kept as-is.
    """
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        return None, None  # not a Pillow-readable image (e.g. .wmf, .emf)

    orig_format = (img.format or "").upper()
    has_alpha = img.mode in ("RGBA", "LA") or (
        img.mode == "P" and "transparency" in img.info
    )

    # Resize if needed
    w, h = img.size
    longest = max(w, h)
    if longest > max_dim:
        scale = max_dim / float(longest)
        new_size = (max(1, int(w * scale)), max(1, int(h * scale)))
        img = img.resize(new_size, Image.LANCZOS)

    buf = io.BytesIO()

    if has_alpha or keep_png or orig_format == "GIF":
        # Preserve transparency / animation-capable formats as PNG
        if img.mode not in ("RGBA", "RGB", "P", "LA", "L"):
            img = img.convert("RGBA" if has_alpha else "RGB")
        img.save(buf, format="PNG", optimize=True)
        return buf.getvalue(), "png"
    else:
        if img.mode != "RGB":
            img = img.convert("RGB")
        img.save(buf, format="JPEG", quality=quality, optimize=True, progressive=True)
        return buf.getvalue(), "jpg"


def compress_docx(input_path: str, output_path: str, max_dim: int, quality: int, keep_png: bool):
    if not os.path.isfile(input_path):
        sys.exit(f"Input file not found: {input_path}")

    orig_size = os.path.getsize(input_path)
    renamed = {}  # old archive path -> new archive path (only for ext changes)

    with zipfile.ZipFile(input_path, "r") as zin:
        names = zin.namelist()
        infos = {i.filename: i for i in zin.infolist()}

        # First pass: process images, decide renames
        new_media = {}  # new filename -> new bytes
        for name in names:
            if name.startswith(MEDIA_PREFIX) and not name.endswith("/"):
                data = zin.read(name)
                new_bytes, new_ext = process_image(data, max_dim, quality, keep_png)
                if new_bytes is None:
                    continue  # keep original as-is later
                base, old_ext = os.path.splitext(name)
                old_ext = old_ext.lstrip(".").lower()
                if new_ext != old_ext and old_ext in ("png", "bmp", "tif", "tiff", "gif"):
                    new_name = f"{base}.{new_ext}"
                    renamed[name] = new_name
                    new_media[new_name] = new_bytes
                else:
                    new_media[name] = new_bytes

        converting_to_jpg = any(n.endswith(".jpg") for n in renamed.values())

        # Second pass: write output zip
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in names:
                if name in renamed:
                    continue  # handled via new_media under the new name
                info = infos[name]
                if name in new_media:
                    data = new_media[name]
                elif name.startswith(MEDIA_PREFIX) and not name.endswith("/"):
                    data = zin.read(name)  # unprocessable image, keep original
                else:
                    data = zin.read(name)
                    text_types = (".xml", ".rels")
                    if name.endswith(text_types) and renamed:
                        try:
                            text = data.decode("utf-8")
                        except UnicodeDecodeError:
                            text = None
                        if text is not None:
                            changed = False
                            for old_name, new_name in renamed.items():
                                old_base = os.path.basename(old_name)
                                new_base = os.path.basename(new_name)
                                if old_base in text:
                                    text = text.replace(old_base, new_base)
                                    changed = True
                            if name == "[Content_Types].xml" and renamed:
                                for old_name, new_name in renamed.items():
                                    if new_name.endswith(".jpg"):
                                        new_base = os.path.basename(new_name)
                                        pattern = (
                                            r'(PartName="[^"]*' + re.escape(new_base)
                                            + r'"\s+ContentType=")[^"]*(")'
                                        )
                                        replaced = re.sub(pattern, r"\1image/jpeg\2", text)
                                        if replaced != text:
                                            text = replaced
                                            changed = True
                            if (
                                name == "[Content_Types].xml"
                                and converting_to_jpg
                                and 'Extension="jpg"' not in text
                                and 'Extension="jpeg"' not in text
                            ):
                                text = text.replace(
                                    "</Types>",
                                    '<Default Extension="jpg" ContentType="image/jpeg"/></Types>',
                                )
                                changed = True
                            if changed:
                                data = text.encode("utf-8")
                zout.writestr(info, data)

            # Write the renamed media entries themselves
            for old_name, new_name in renamed.items():
                data = new_media[new_name]
                zout.writestr(new_name, data)

    new_size = os.path.getsize(output_path)
    saved = orig_size - new_size
    pct = (saved / orig_size * 100) if orig_size else 0
    print(f"Original: {human_mb(orig_size)}")
    print(f"New:      {human_mb(new_size)}")
    print(f"Saved:    {human_mb(saved)} ({pct:.1f}%)")


def main():
    parser = argparse.ArgumentParser(description="Shrink a .docx by recompressing its images.")
    parser.add_argument("input", help="Path to the source .docx")
    parser.add_argument("output", help="Path to write the compressed .docx")
    parser.add_argument("--max-dim", type=int, default=1600,
                         help="Max width/height in pixels for any image (default: 1600)")
    parser.add_argument("--quality", type=int, default=75,
                         help="JPEG quality 1-95 (default: 75)")
    parser.add_argument("--keep-png", action="store_true",
                         help="Keep all images as PNG instead of converting to JPEG")
    args = parser.parse_args()

    compress_docx(args.input, args.output, args.max_dim, args.quality, args.keep_png)


if __name__ == "__main__":
    main()