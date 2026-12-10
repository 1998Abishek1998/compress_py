"""Self-check for shrink.py: python test_shrink.py"""
import io
import tempfile
from pathlib import Path

from docx import Document
from docx.shared import Inches
from PIL import Image

import shrink


def noisy(w, h, mode="RGB"):
    return Image.effect_noise((w, h), 60).convert(mode)


# Guard needed: shrink.main() starts worker processes, which re-import this file on macOS/Windows.
def run():
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        src = d / "in"
        (src / "chapter").mkdir(parents=True)

        # big opaque PNG -> should become a smaller JPG, resized
        noisy(3000, 2000).save(src / "chapter" / "big.png")
        # rotated phone JPEG: EXIF orientation 6 must be baked in (w/h swapped)
        im = noisy(1200, 800)
        ex = im.getexif(); ex[274] = 6
        im.save(src / "rot.jpg", exif=ex.tobytes(), quality=95)
        # docx with an opaque PNG inside
        png = io.BytesIO(); noisy(2500, 2500).save(png, "PNG"); png.seek(0)
        doc = Document(); doc.add_picture(png, width=Inches(3)); doc.save(src / "album.docx")
        # text file -> xz
        (src / "notes.txt").write_text("hello world " * 5000)
        # already-compressed file -> copied as-is, not .xz
        (src / "clip.mp4").write_bytes(b"\x00" * 10000)

        out = d / "out"
        shrink.main([str(src), "-o", str(out), "--max-dim", "1000", "--target-kb", "150"])
        o = out / "in"

        big = o / "chapter" / "big.jpg"
        assert big.exists() and max(Image.open(big).size) == 1000
        assert big.stat().st_size <= 150 * 1024
        w, h = Image.open(o / "rot.jpg").size; assert h > w, "EXIF rotation not applied"
        assert (o / "album.docx").stat().st_size < (src / "album.docx").stat().st_size
        Document(o / "album.docx")  # still opens
        names = __import__("zipfile").ZipFile(o / "album.docx").namelist()
        assert any(n.endswith(".jpg") for n in names) and not any(n.startswith("word/media/") and n.endswith(".png") for n in names)
        assert (o / "notes.txt.xz").exists()
        assert (o / "clip.mp4").read_bytes() == (src / "clip.mp4").read_bytes()
        assert not (o / "clip.mp4.xz").exists()

    print("all checks passed")


if __name__ == "__main__":
    run()
