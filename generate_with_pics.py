"""
Fills the Photo Album template with real images, organized into chaptered
sections by relationship-timeline folder, each with a short story summary
at the start and end of the section.

Setup (run once - same venv as shrink.py):
    pip install python-docx Pillow

Usage:
    1. Activate your venv if it isn't already active.
    2. Shrink your photos first (see README):
         python shrink.py photos -o photos_small --max-dim 1000 --target-kb 300
       IMAGES_DIR_RAW below already points at the result. It should
       contain one subfolder per chapter (start_of_relation, office_times,
       dating_period, marrige, honeymoon, with_my_family, she_went_away,
       tour, mountains, video_calls, chats).
    3. Within each subfolder, rename files with a numeric prefix if you
       want to control the order they appear in (e.g. 01_wedding.jpg,
       02_venue.jpg...) - the script sorts filenames alphabetically
       within each folder.
    4. Each folder can hold anywhere from a handful up to ~150 photos -
       the script paginates automatically, 6 photos per page, no matter
       how many are in a folder.
    5. Run:  python generate_with_pics.py
    6. Open Photo_Album_Filled.docx, fill in the real captions (each one
       is pre-filled with the photo's filename so you know which is
       which), review the chapter intro/outro text, then
       File > Save As > PDF.
"""

from pathlib import Path
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---- 1. EDIT THIS -------------------------------------------------------

# Folder containing the chapter subfolders, relative to THIS SCRIPT'S location.
# Output of: python shrink.py photos -o photos_small --max-dim 1000 --target-kb 300
# (~1000 px is plenty for 3"-wide photos; 1600 px makes the album ~2.5x bigger)
IMAGES_DIR_RAW = "./photos_small/photos"

APPLICANT_NAME = "Abishek Timsina"
SPOUSE_NAME = "Rupa Aryal"

# ---- 2. Chapter order and story text -------------------------------------
# Reading order for the album. Folder names must match your subfolder
# names on disk exactly (case-sensitive on most systems). If a folder is
# missing or empty, the script skips it with a warning instead of failing.

FOLDER_ORDER = [
    "start_of_relation",
    "office_times",
    "dating_period",
    "marrige",
    "honeymoon",
    "with_my_family",
    "she_went_away",
    "tour",
    "mountains",
    "video_calls",
    "chats",
]

# title, intro (shown before the photos), outro (shown after the photos)
CHAPTERS = {
    "start_of_relation": {
        "title": "Where It Began",
        "intro": (
            "It all started in June 2023, when Abishek and Rupa first crossed paths "
            "at the same office in Kathmandu. There was no grand introduction, no "
            "setup by friends or family - just two people whose working lives happened "
            "to overlap. What began as a few quiet glances slowly turned into something "
            "neither of us expected, a curiosity we didn't yet have words for."
        ),
        "outro": (
            "These early, unspoken moments were the first steps of a relationship that "
            "would grow steadily, quietly, and then all at once, over the months that followed."
        ),
    },
    "office_times": {
        "title": "Life at the Office",
        "intro": (
            "In the weeks that followed, our paths kept crossing around the office - "
            "in the parking lot as we arrived for the day, on the terrace during breaks, "
            "in the lifts and stairwells between floors, and at office events where we'd "
            "always somehow end up in the same corner of the room. Long before we ever "
            "spoke properly, our eyes had already started finding each other."
        ),
        "outro": (
            "By July 2023, the glances turned into conversation, and we had finally "
            "started talking regularly. What began as curiosity slowly became something "
            "we both looked forward to - the best part of the workday."
        ),
    },
    "dating_period": {
        "title": "Getting to Know Each Other",
        "intro": (
            "Our bond deepened around our birthdays, which fall only nine days apart - "
            "a small coincidence that became something we both cherished, and one of "
            "the first things that made our connection feel a little bit like fate. "
            "We celebrated together, and it was in those days that the friendship "
            "started to feel like something more."
        ),
        "outro": (
            "By October 2023, our relationship had become romantic, and by November we "
            "knew, without needing to say it out loud at first, that we wanted to build "
            "a future together."
        ),
    },
    "marrige": {
        "title": "Our Marriage",
        "intro": (
            "In November 2023, we decided to marry and introduced each other to our "
            "families, who gave us their full blessing. It was a nervous, exciting time - "
            "two families meeting for the first time, sizing up not just a match but a "
            "future, and finding, to our relief, that they liked what they saw."
        ),
        "outro": (
            "We were married in January 2024, surrounded by both our families - the "
            "formal beginning of a life we'd already started building in every way "
            "that mattered."
        ),
    },
    "honeymoon": {
        "title": "Our Honeymoon",
        "intro": (
            "We began our married life with a honeymoon ride to Sailung, on a scooter, "
            "taking in the hills around the Kathmandu Valley. It wasn't extravagant - "
            "just the two of us, the open road, and the quiet hill towns of home - but "
            "it was exactly the start we wanted."
        ),
        "outro": (
            "It was the first of many adventures we would go on to share as a married "
            "couple, and a preview of the way we'd choose to spend our time together: "
            "on the road, close to home, close to each other."
        ),
    },
    "with_my_family": {
        "title": "Time With Family",
        "intro": (
            "Throughout our marriage, we made a point of spending time with both our "
            "families regularly - Sunday visits, festivals, small celebrations that "
            "gave us every excuse to gather - as family remains an important part of "
            "our life together."
        ),
        "outro": (
            "Our families have supported our relationship at every step along the way, "
            "and that support has only grown stronger with time and distance."
        ),
    },
    "she_went_away": {
        "title": "When She Left for Canada",
        "intro": (
            "In August 2024, Rupa travelled to Canada to begin her studies, a goal she "
            "had been working toward long before we ever met. This marked the beginning "
            "of a period of physical separation for us - the first real test of a "
            "marriage that had, until then, been built on daily closeness."
        ),
        "outro": (
            "Despite the distance, we stayed committed to each other and to the life we "
            "were building together, even when the time difference and the empty side "
            "of the bed made it harder than either of us admitted at the time."
        ),
    },
    "tour": {
        "title": "Reuniting - Our Road Trip",
        "intro": (
            "After nearly a year and a half apart, Rupa made a surprise visit back to "
            "Nepal to see her parents, and we set out on a motorbike trip together to "
            "make up for lost time - to remember, in person, what we'd been holding on "
            "to through every video call."
        ),
        "outro": (
            "We rode together through Manang, Pokhara, Dolakha, and Tatopani near the "
            "Nepal-China border, chasing daylight and each other's company in equal measure."
        ),
    },
    "mountains": {
        "title": "Into the Mountains",
        "intro": (
            "Our trip took us into the hills and mountains of Nepal, including a high "
            "rope swing from over 200 metres - a small, exhilarating adventure we shared "
            "together, the kind of moment that's more fun because there's someone beside "
            "you to be terrified with."
        ),
        "outro": (
            "These days together reminded us both why we chose this path in the first "
            "place, and gave us new memories to carry back across the distance."
        ),
    },
    "video_calls": {
        "title": "Staying Connected - Video Calls",
        "intro": (
            "Even from opposite sides of the world, we stayed connected through regular "
            "video calls, keeping our daily lives close despite the distance - dinners "
            "eaten together on screen, mornings and evenings that never quite lined up "
            "but always found a way to meet in the middle."
        ),
        "outro": (
            "These calls became the quiet, constant thread holding our marriage together, "
            "proof that presence isn't only measured in the same room."
        ),
    },
    "chats": {
        "title": "Staying Connected - Messages",
        "intro": (
            "Alongside our calls, constant daily messages kept us close through the "
            "months apart - the small updates, the good mornings and good nights, the "
            "things too minor to save for a call but too important to skip."
        ),
        "outro": (
            "Together, these years of communication, travel, and shared milestones "
            "reflect a relationship built on trust and commitment - and this album is "
            "a record of it."
        ),
    },
}
# ---- (rarely needs changing) --------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
IMAGES_DIR = (BASE_DIR / IMAGES_DIR_RAW).resolve()
OUTPUT_FILE = BASE_DIR / "Photo_Album_Filled.docx"

PHOTOS_PER_PAGE = 6  # 2 columns x 3 rows, matches the album template
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}

COL_WIDTH_IN = 3.1
PHOTO_ROW_HEIGHT_IN = 1.75  # heading + intro + 3 rows fit on one Letter/A4 page
CAPTION_ROW_HEIGHT_IN = 0.35
BORDER_COLOR = "999999"


def set_cell_border(cell, edges=("top", "bottom", "left", "right"), size=6, color=BORDER_COLOR):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in edges:
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:color"), color)
        borders.append(el)
    tc_pr.append(borders)


def add_photo_cell(cell, img_path):
    cell.width = Inches(COL_WIDTH_IN)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    if img_path is None:
        return

    set_cell_border(cell)
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()

    with Image.open(img_path) as im:
        w, h = im.size
    aspect = w / h
    box_aspect = COL_WIDTH_IN / PHOTO_ROW_HEIGHT_IN

    if aspect > box_aspect:
        disp_w = COL_WIDTH_IN * 0.92
        disp_h = disp_w / aspect
    else:
        disp_h = PHOTO_ROW_HEIGHT_IN * 0.92
        disp_w = disp_h * aspect

    run.add_picture(str(img_path), width=Inches(disp_w), height=Inches(disp_h))


def add_caption_cell(cell, img_path):
    cell.width = Inches(COL_WIDTH_IN)

    if img_path is None:
        return

    set_cell_border(cell, edges=("bottom", "left", "right"))
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(img_path.stem).font.size = Pt(8)  # placeholder: replace with the real caption in Word


def load_images(folder):
    if not folder.exists():
        return []
    return sorted(
        f for f in folder.iterdir()
        if f.is_file() and f.suffix.lower() in IMAGE_EXTENSIONS
    )


def chunk(seq, size):
    return [seq[i:i + size] for i in range(0, len(seq), size)]


def build_photo_grid(document, images):
    table = document.add_table(rows=0, cols=2)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i in range(0, PHOTOS_PER_PAGE, 2):
        left = images[i] if i < len(images) else None
        right = images[i + 1] if i + 1 < len(images) else None

        photo_row = table.add_row()
        photo_row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        photo_row.height = Inches(PHOTO_ROW_HEIGHT_IN)
        cells = photo_row.cells
        add_photo_cell(cells[0], left)
        add_photo_cell(cells[1], right)

        caption_row = table.add_row()
        caption_row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        caption_row.height = Inches(CAPTION_ROW_HEIGHT_IN)
        ccells = caption_row.cells
        add_caption_cell(ccells[0], left)
        add_caption_cell(ccells[1], right)


def add_story_paragraph(document, text, size=10, italic=True, space_after=12):
    p = document.add_paragraph()
    run = p.add_run(text)
    run.italic = italic
    run.font.size = Pt(size)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def build_folder_section(document, folder_key, images):
    meta = CHAPTERS.get(folder_key, {})
    title = meta.get("title", folder_key.replace("_", " ").title())
    intro = meta.get("intro", "")
    outro = meta.get("outro", "")

    document.add_heading(title, level=2)
    if intro:
        add_story_paragraph(document, intro)

    if not images:
        add_story_paragraph(document, "[No photos found in this folder yet.]", italic=True, size=9)
    else:
        pages = chunk(images, PHOTOS_PER_PAGE)
        for i, page_imgs in enumerate(pages):
            if i:
                document.add_page_break()  # one 6-photo grid per page
            build_photo_grid(document, page_imgs)

    if outro:
        add_story_paragraph(document, outro, space_after=0)


def main():
    if not IMAGES_DIR.exists():
        raise FileNotFoundError(
            f"Folder not found: {IMAGES_DIR}\nEdit IMAGES_DIR_RAW at the top of this script."
        )

    # Load images per chapter folder, preserving FOLDER_ORDER
    sections = []
    total_images = 0
    for folder_key in FOLDER_ORDER:
        folder_path = IMAGES_DIR / folder_key
        images = load_images(folder_path)
        if not folder_path.exists():
            print(f"Warning: folder not found, skipping: {folder_path}")
        elif not images:
            print(f"Warning: no images found in: {folder_path}")
        sections.append((folder_key, images))
        total_images += len(images)

    if total_images == 0:
        print(f"No image files found in any chapter folder under {IMAGES_DIR}")
        return

    document = Document()
    document.add_heading("Photographic Evidence of Relationship", level=1)
    run = document.add_paragraph().add_run(
        f"{APPLICANT_NAME} & {SPOUSE_NAME} — Spousal Open Work Permit Application"
    )
    run.bold = True
    document.add_page_break()

    for i, (folder_key, images) in enumerate(sections):
        if i:
            document.add_page_break()  # each chapter starts on a new page
        build_folder_section(document, folder_key, images)

    document.save(OUTPUT_FILE)
    print(f"Done: {total_images} photos across {len(sections)} chapters -> {OUTPUT_FILE}")


if __name__ == "__main__":
    try:
        main()
    except FileNotFoundError as e:
        print(e)