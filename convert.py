"""
Catertrax Cover Sheet -> Excel converter (offline, VS Code, Python).

What it does
------------
Reads a Catertrax "Cover Sheets" PDF (one day per page, one boxed row per
order) and writes one Excel row per order, in the exact column layout
defined in COLUMNS below.

Why this needs OCR
------------------
The PDFs Catertrax prints are IMAGE PDFs - the page is a picture, there is
no text inside the file for a normal PDF reader to find. So this script:

1. Renders each PDF page to an image (PyMuPDF, 300 DPI).
2. Runs Tesseract OCR on the image to get every word, its position
   (x, y) and its confidence (0-100).
3. Finds each order by its 7-digit order number on the left edge.
4. Splits each order's box into column zones by horizontal position
   (the sheet layout is fixed, so position is reliable).
5. Pulls each labelled field out of its zone with a small pattern
   ("Food Ready:", "Guest Count:", ...).
6. Writes everything to .xlsx with openpyxl.

If Catertrax ever gives you a REAL text PDF (an export, not a print),
the script uses the text directly instead of OCR and is near 100%
accurate - same zone logic, no OCR step.

Setup (one time, needs internet only for the installs)
------------------------------------------------------
Windows:
  1. Install Python 3.11+ from python.org (tick "Add python to PATH").
  2. Install Tesseract OCR from https://github.com/UB-Mannheim/tesseract/wiki
     (during install, tick "Add to PATH" if offered; otherwise note the
     install folder, e.g. C:\\Program Files\\Tesseract-OCR).
  3. In VS Code, open this folder, open a terminal (Ctrl+`) and run:
         python -m venv .venv
         .venv\\Scripts\\activate
         pip install -r requirements.txt
  4. If Tesseract is not on your PATH, edit TESSERACT_CMD below to point
     at tesseract.exe.

Mac:
  1. brew install python tesseract
  2. python3 -m venv .venv && source .venv/bin/activate
  3. pip install -r requirements.txt

Run (offline after setup)
-------------------------
  python convert.py cover_page.pdf
  python convert.py cover_page.pdf -o Friday_Oct_2.xlsx
  python convert.py folder_of_pdfs/ -o week.xlsx     (all PDFs in a folder)

The output has one sheet ("Orders") plus a "Check" column: any row with
a low OCR confidence, or a blank Order No / Address / Guest Count, is
marked REVIEW so you can eyeball it before using the sheet. OCR is very
good on a clean print but it can still mix up 1/I and 0/O - never trust
an address or postal code blindly.
"""

import argparse
import os
import re
import sys
from pathlib import Path

# --------------------------------------------------------------------------
# SETTINGS - change these to match your sheet / Excel layout
# --------------------------------------------------------------------------

# If tesseract is not on your PATH, put the full path here, e.g.
#   r"C:\Program Files\Tesseract-OCR\tesseract.exe"
# Leave as "tesseract" if it is on the PATH.
TESSERACT_CMD = "tesseract"


def _bundled_tesseract():
    """Tesseract shipped inside a packaged app (PyInstaller onefile).

    build.bat bundles the whole Tesseract folder as ``tesseract/`` next
    to the program, so the .exe works on a computer that never installed
    Tesseract. Returns that tesseract.exe path, or None when running
    unpackaged (plain ``python convert.py`` / ``python app.py``).
    """
    base = getattr(sys, "_MEIPASS", None)
    if not base:
        return None
    folder = Path(base) / "tesseract"
    exe = folder / ("tesseract.exe" if os.name == "nt" else "tesseract")
    if exe.is_file():
        tessdata = folder / "tessdata"
        if tessdata.is_dir():
            # Tell the bundled tesseract where its language files live.
            os.environ.setdefault("TESSDATA_PREFIX", str(tessdata))
        return str(exe)
    return None


def _resolve_tesseract():
    """Which tesseract to run: the bundled one if packaged, else the setting."""
    return _bundled_tesseract() or TESSERACT_CMD

# Render resolution for OCR. 300 is the sweet spot for printed sheets.
DPI = 300

# Tesseract page-segmentation mode. Leave empty for the default (PSM 3,
# fully automatic). PSM 6 was tested on the Oct 2 sheet: it found one
# lone single-digit Guest Count ("9") that PSM 3 misses, but it merged
# lines from neighbouring columns and dropped the score from 189/192
# cells to 148/192. So the default stays, and a missing Guest Count is
# instead recovered by a targeted second pass (_rescue_guest_count:
# crop that row's Guest Count zone, PSM 7, digits only), which finds
# the "9" without touching any other row.
OCR_CONFIG = ""

# An order number is 7 digits sitting at the left edge of a row.
ORDER_RE = re.compile(r"^\d{7}$")

# Crop box for the Guest Count rescue pass (_rescue_guest_count).
# Deliberately wider on the left (0.42) than ZONES["guests"] (0.44):
# the "G" of "Guest Count:" starts at x ~0.435, and cropping at 0.44
# slices it in half — Tesseract then reads the half-G as a "5", so a
# Guest Count of 9 came back as 59. The rescue is digits-only, so the
# half-G is the only thing that can leak in; 0.42 keeps it whole.
RESCUE_GUESTS_X = (0.42, 0.56)

# Words that can trail a Day Number but are NOT part of the customer
# name: time-of-day markers (AM/PM) and meal/menu descriptors
# (SALAD, FRUIT, LUNCH...). They are trimmed off the end of the
# customer name. Add a word here if a new descriptor shows up.
DAY_NAME_TAIL = {
    "AM", "PM",
    "SALAD", "FRUIT", "LUNCH", "BREAKFAST", "DINNER", "BRUNCH",
    "SNACK", "COFFEE", "G&G",
}

# Column zones as fractions of the page width (left -> right).
# Calibrated from the Friday, October 2, 2026 cover sheet.
#   order | event contact | times | guest count | address | right-hand details
# The times/guest boundary is 0.44, not 0.42: on the Nov 10, 2026 sheet
# a long time like "12:01:30 AM" pushes its AM to x-centre ~0.426,
# past 0.42, and the old boundary silently dropped it ("12:01:30"
# with no AM). The guest label starts at x ~0.44, so 0.44 keeps both
# sides intact.
ZONES = {
    "order": (0.00, 0.11),
    "contact": (0.11, 0.26),
    "times": (0.26, 0.44),
    "guests": (0.44, 0.56),
    "address": (0.56, 0.75),
    "right": (0.75, 1.01),
}

# --------------------------------------------------------------------------
# OUTPUT FORMATS
# --------------------------------------------------------------------------
# The converter reads the cover sheet into the fields above, then writes
# the Excel file in one of two layouts. Change OUTPUT_FORMAT to switch.
#   "driver" - the driver schedule (default): the format Tom uses day to
#              day, with Driver / Vehicle / Notes left blank to fill in.
#   "cover"  - one column per cover-sheet field, for checking the raw read.
OUTPUT_FORMAT = "driver"

# Cover-sheet layout: one column per field on the printed sheet.
COVER_COLUMNS = [
    "Date",
    "Order No",
    "Event Contact",
    "Shipped By",
    "Food Ready",
    "Ship Time",
    "Arrival Time",
    "Guest Count",
    "Address",
    "City",
    "Postal Code",
    "Floor",
    "Room #",
    "Event Name",
    "Day Number",
    "Sales Person",
    "Check",
]

# Driver-schedule layout, as in Tom's schedule sheet:
#   Driver | GC Sales Contact | Vehicle | Ready | Ship | Arrival |
#   Customer | Address | Floor, Room | Contact | Guest Count |
#   Order # | Notes
# Column K is blank on purpose (Tom's own sheet leaves it blank too):
# the Contact column is merged across J:K so long contact details
# (name + phone number) fit, and Guest Count / Order # / Notes /
# Check sit one column further right than they used to.
# How each column is filled from the cover sheet:
#   Driver           - NOT on the cover sheet: left blank, fill in by hand
#   GC Sales Contact - Sales Person on the cover sheet (Khushi, Melody...)
#   Vehicle          - NOT on the cover sheet: left blank, fill in by hand
#   Ready / Ship / Arrival - Food Ready / Ship Time / Arrival Time
#   Customer         - the name from "Day Number": the word after the day
#                      code — "FRI #4 STRIPE AM" gives STRIPE, "FRI #1A
#                      UBER SALAD" gives UBER, "FRI # SNAPCHAT AM" gives
#                      SNAPCHAT. Falls back to "Shipped By" (shortened,
#                      e.g. Uber) or the Event Contact when a row has no
#                      Day Number.
#   Address          - street address as printed (city/postal code are in
#                      the cover layout if you need them)
#   Floor, Room      - Floor and Room # joined together
#   Contact          - Event Contact name. Phone numbers are NOT on the
#                      cover sheet, so add them by hand if you need them.
#   Guest Count      - Guest Count
#   Order #          - the day-number code from "Day Number": "FRI #1A
#                      UBER SALAD" becomes "1A", "FRI #4 STRIPE AM"
#                      becomes "4". Falls back to the 7-digit order number
#                      when there is no Day Number.
#   Notes            - Event Name when there is one ("Lunch", "Club Med"),
#                      otherwise blank for hand-written notes.
DRIVER_COLUMNS = [
    "Driver",
    "GC Sales Contact",
    "Vehicle",
    "Ready",
    "Ship",
    "Arrival",
    "Customer",
    "Address",
    "Floor, Room",
    "Contact",
    "",
    "Guest Count",
    "Order #",
    "Notes",
    "Check",
]

COLUMN_WIDTHS = {
    "Date": 22, "Order No": 11, "Event Contact": 20, "Shipped By": 18,
    "Food Ready": 12, "Ship Time": 12, "Arrival Time": 13,
    "Guest Count": 12, "Address": 30, "City": 13, "Postal Code": 12,
    "Floor": 22, "Room #": 20, "Event Name": 20, "Day Number": 20,
    "Sales Person": 13, "Check": 30,
    "Driver": 14, "GC Sales Contact": 16, "Vehicle": 12, "Ready": 12,
    "Ship": 12, "Arrival": 13, "Customer": 16, "Floor, Room": 26,
    "Contact": 22, "Order #": 10, "Notes": 22,
}

# Backwards-compatible name: COLUMNS is the cover layout.
COLUMNS = COVER_COLUMNS


def _day_code(day_number, order_no):
    """Short code from a Day Number, e.g. 'FRI #1A UBER SALAD' -> '1A'.

    The code is the token right after '#', but only when it contains a
    digit. 'FRI # SNAPCHAT AM' has no code (SNAPCHAT is the customer
    name, not a code), so it falls back to the 7-digit order number.
    """
    m = re.search(r"#\s*([A-Za-z0-9]+)", day_number or "")
    if m and any(ch.isdigit() for ch in m.group(1)):
        return m.group(1)
    return order_no or ""


def _customer_from_day(day_number):
    """Customer name from the Day Number.

    All the text after the day code, not just the first word:
    'FRI #11 CANADA DECOUVERTE' -> 'CANADA DECOUVERTE',
    'FRI #4 STRIPE AM' -> 'STRIPE', 'FRI #1A UBER SALAD' -> 'UBER',
    'FRI # SNAPCHAT AM' -> 'SNAPCHAT'. Trailing descriptors that
    are not part of the name (AM/PM and meal words) are trimmed.
    """
    m = re.search(r"#\s*(.+)", day_number or "")
    if not m:
        return ""
    tokens = m.group(1).split()
    if not tokens:
        return ""
    if any(ch.isdigit() for ch in tokens[0]):
        tokens = tokens[1:]  # drop the day code (1A, 4, 10...)
    while tokens and tokens[-1].upper() in DAY_NAME_TAIL:
        tokens.pop()
    return " ".join(tokens)


def _customer(row):
    name = _customer_from_day(row.get("Day Number", ""))
    if name:
        return name
    # No Day Number on the row: fall back to who shipped it, then the
    # Event Contact.
    shipped = (row.get("Shipped By") or "").strip()
    if shipped:
        # "Uber Canada Inc." -> "Uber" (the name used on the schedule).
        return re.sub(r"\s+Canada Inc\.?$", "", shipped, flags=re.IGNORECASE)
    return row.get("Event Contact", "")


def to_driver_row(row):
    """Convert one parsed cover-sheet row into a driver-schedule row."""
    floor_room = ", ".join(
        part for part in (row.get("Floor", ""), row.get("Room #", ""))
        if part)
    return {
        "Driver": "",
        "GC Sales Contact": row.get("Sales Person", ""),
        "Vehicle": "",
        "Ready": row.get("Food Ready", ""),
        "Ship": row.get("Ship Time", ""),
        "Arrival": row.get("Arrival Time", ""),
        "Customer": _customer(row),
        "Address": row.get("Address", ""),
        "Floor, Room": floor_room,
        "Contact": row.get("Event Contact", ""),
        "Guest Count": row.get("Guest Count", ""),
        "Order #": _day_code(row.get("Day Number", ""), row.get("Order No", "")),
        "Notes": row.get("Event Name", ""),
        "Check": row.get("Check", ""),
    }

# "Label:" -> column, and which zone that label lives in.
# KEY LAYOUT FACT: on this sheet the value is on the line BELOW its
# label ("Event Contact:" on one line, the name on the next),
# and a value can wrap over two lines ("FRI #4" / "STRIPE AM").
# So fields are parsed line-by-line, not with a same-line regex.
LABELS = [
    ("contact", "Event Contact", "Event Contact"),
    ("contact", "Shipped By", "Shipped By"),
    ("times", "Food Ready", "Food Ready"),
    ("times", "Ship Time", "Ship Time"),
    ("times", "Arrival Time", "Arrival Time"),
    ("guests", "Guest Count", "Guest Count"),
    ("address", "Address", "Address"),
    ("address", "City", "City"),
    ("address", "Postal Code", "Postal Code"),
    ("address", "Zip Code", "Postal Code"),
    ("right", "Floor", "Floor"),
    ("right", "Room #", "Room #"),
    ("right", "Event Name", "Event Name"),
    ("right", "Day Number", "Day Number"),
    ("right", "Sales Person", "Sales Person"),
]

# Canadian postal code: letter-digit-letter digit-letter-digit.
POSTAL_RE = re.compile(r"^[A-Z]\d[A-Z] \d[A-Z]\d$")

# Words that belong to a label but got split across lines are joined back
# together when we rebuild each zone's text line by line, so a value like
# "1 University\nAvenue" becomes "1 University Avenue".


# --------------------------------------------------------------------------
# Step 1 - get words (text + position + confidence) for one page
# --------------------------------------------------------------------------

def page_words(pdf_path, page_no):
    """Return (words, page_date, used_ocr).

    words: list of dicts {text, x0, y0, x1, y1, conf} in 0-1 page coords.
    If the page already contains real text, use it (conf = 100).
    Otherwise render the page and OCR it.
    """
    import pymupdf

    doc = pymupdf.open(pdf_path)
    page = doc[page_no]
    page_w, page_h = page.rect.width, page.rect.height

    # --- Path A: real text in the PDF (fast, accurate) ---
    text_words = page.get_text("words")  # x0, y0, x1, y1, word, block, line, no
    if text_words and sum(len(w[4]) for w in text_words) > 50:
        words = [
            {"text": w[4], "x0": w[0] / page_w, "y0": w[1] / page_h,
             "x1": w[2] / page_w, "y1": w[3] / page_h, "conf": 100,
             "line": (w[5], w[6])}
            for w in text_words
        ]
        return words, _find_date(page.get_text()), False

    # --- Path B: image PDF -> render + OCR ---
    import pytesseract
    from PIL import Image
    import io

    pytesseract.pytesseract.tesseract_cmd = _resolve_tesseract()
    pix = page.get_pixmap(dpi=DPI)
    img = Image.open(io.BytesIO(pix.tobytes("png")))
    data = pytesseract.image_to_data(
        img, config=OCR_CONFIG, output_type=pytesseract.Output.DATAFRAME)
    words = []
    for _, r in data.dropna(subset=["text"]).iterrows():
        text = str(r["text"])
        y_centre = (r["top"] + r["height"] / 2) / img.height
        # Drop the page footer: the coversheet URL and date sit at the
        # very bottom of the page (y > 0.96) and otherwise get merged
        # into the last order's fields (contact, guest count, postal
        # code). Nothing a real order needs lives down there.
        if y_centre > 0.96:
            continue
        if "http" in text.lower() or "coversheet" in text.lower():
            continue
        words.append({
            "text": text,
            "x0": r["left"] / img.width,
            "y0": r["top"] / img.height,
            "x1": (r["left"] + r["width"]) / img.width,
            "y1": (r["top"] + r["height"]) / img.height,
            "conf": float(r["conf"]) if float(r["conf"]) >= 0 else 0.0,
            "line": (int(r["block_num"]), int(r["par_num"]), int(r["line_num"])),
        })
    full_text = pytesseract.image_to_string(img, config=OCR_CONFIG)
    return words, _find_date(full_text), True


DATE_RE = re.compile(
    r"(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),\s+"
    r"(January|February|March|April|May|June|July|August|September|October|"
    r"November|December)\s+\d{1,2},\s+\d{4}"
)


def _find_date(text):
    m = DATE_RE.search(text or "")
    return m.group(0) if m else ""


def _parse_sheet_date(text):
    """Parse "Wednesday, November 11, 2026" into a date, or None.

    The weekday written on the sheet is not trusted - it is computed
    from the date itself, so an OCR misread of the weekday cannot put
    the wrong day in the file name.
    """
    import datetime
    m = DATE_RE.search(text or "")
    if not m:
        return None
    try:
        return datetime.datetime.strptime(
            m.group(0), "%A, %B %d, %Y").date()
    except ValueError:
        return None


def driver_schedule_name(sheet_date, fallback_stem):
    """Output filename for a driver schedule.

    Tom's format is "Driver's Schedule R/A - 1110 Tuesday", but
    Windows does not allow "/" in a file name at all, so it is written
    "R-A" instead - the file would not save otherwise. When the cover
    page carries no readable date, fall back to the input file's name.
    """
    d = _parse_sheet_date(sheet_date)
    if d is None:
        return f"{fallback_stem}.xlsx"
    return (f"Driver's Schedule R-A - {d.month:02d}{d.day:02d} "
            f"{d.strftime('%A')}.xlsx")


def _dedupe_part(value):
    """One piece of the pickup dedupe key, normalised.

    Numbers collapse to their plain form (a floor written 10.0 and a
    floor written "10" are the same floor), text is stripped, lowercased
    and whitespace-collapsed, so the same place written two slightly
    different ways still merges to one pickup line.
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        return str(int(value)) if float(value).is_integer() else str(value)
    text = str(value).strip().casefold()
    if not text:
        return ""
    try:
        num = float(text)
        return str(int(num)) if num.is_integer() else text
    except ValueError:
        return " ".join(text.split())


_ADDRESS_ABBREV = {
    "ave": "avenue", "av": "avenue", "st": "street", "str": "street",
    "rd": "road", "blvd": "boulevard", "dr": "drive", "ste": "suite",
    "cres": "crescent", "pl": "place", "ln": "lane", "ct": "court",
    "hwy": "highway",
}

_FLOOR_FILLER = {"floor", "room", "rm", "suite", "ste", "fl"}


def _norm_address(value):
    """An address normalised for comparison: lowercased, punctuation
    dropped, street abbreviations expanded, so "1 University Ave"
    is the same address as "1 University Avenue" (Tom's hand-built
    files write it both ways)."""
    words = []
    for tok in re.split(r"[^a-z0-9]+", _dedupe_part(value)):
        if tok:
            words.append(_ADDRESS_ABBREV.get(tok, tok))
    return " ".join(words)


def _floor_tokens(value):
    """The meaningful tokens of a Floor/Room cell: lowercased,
    ordinal suffixes stripped ("5th" -> "5"), filler words
    ("floor", "room", "suite") dropped. Used to tell whether two
    floor wordings mean the same place ("Cube" vs "CUBE
    BOARDROOM")."""
    tokens = set()
    for tok in re.split(r"[^a-z0-9]+", _dedupe_part(value)):
        if not tok or tok in _FLOOR_FILLER:
            continue
        tok = re.sub(r"^(\d+)(st|nd|rd|th)$", r"\1", tok)
        tokens.add(tok)
    return tokens


def _floors_compatible(a, b):
    """True when two Floor/Room wordings mean the same place: both
    present, and one's tokens are all in the other's ("Cube" is in
    "CUBE BOARDROOM", "10" is in "10, 108"). A blank side is not a
    match here — that case is handled by the single-candidate rule
    in pickups_from_schedules."""
    return bool(a) and bool(b) and (a <= b or b <= a)


# --------------------------------------------------------------------------
# Step 2 - group words into order rows, then into labelled fields
# --------------------------------------------------------------------------

def _zone_lines(words, x_lo, x_hi, y_lo, y_hi):
    """Rebuild the text lines inside one box, top to bottom.

    Lines come from Tesseract's own line grouping (block/par/line), so
    words from two printed lines never get mixed into one line.
    Returns (lines, avg_conf) with lines as plain strings.
    """
    inside = [w for w in words
              if x_lo <= (w["x0"] + w["x1"]) / 2 < x_hi
              and y_lo <= (w["y0"] + w["y1"]) / 2 < y_hi]
    if not inside:
        return [], 0.0
    # Group by vertical position, not by Tesseract's line tuples:
    # Tesseract sometimes splits one printed line into two groups whose
    # tops differ by a hair, which used to sort a value ("Melody") above
    # its own label ("Event Contact:") so the label parser dropped it.
    # Printed lines on this sheet are ~0.011 of the page apart, so a
    # 0.005 clustering tolerance merges split lines without ever joining
    # two real lines.
    by_y = sorted(inside, key=lambda w: (w["y0"] + w["y1"]) / 2)
    groups = []
    for w in by_y:
        yc = (w["y0"] + w["y1"]) / 2
        if groups and abs(yc - groups[-1][0]) <= 0.005:
            groups[-1][1].append(w)
        else:
            groups.append([yc, [w]])
    ordered = [g for _, g in groups]
    lines = [" ".join(x["text"] for x in sorted(g, key=lambda z: z["x0"]))
             for g in ordered]
    conf = sum(w["conf"] for w in inside) / len(inside)
    return lines, conf


def _parse_zone(lines, zone):
    """Pull labelled fields out of one zone's lines.

    A label line ("Food Ready:") takes its value from the rest of that
    line if any, plus the following lines until the next label line.
    """
    zone_labels = [(label, col) for z, label, col in LABELS if z == zone]
    out = {}
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        hit = None
        for label, col in zone_labels:
            m = re.match(rf"{re.escape(label)}\s*:\s*(.*)$", line,
                         flags=re.IGNORECASE)
            if m:
                hit = (label, col, m.group(1).strip())
                break
        if not hit:
            i += 1
            continue
        _, col, rest = hit
        parts = [rest] if rest else []
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if any(re.match(rf"{re.escape(l)}\s*:", nxt, flags=re.IGNORECASE)
                   for l, _ in zone_labels):
                break
            if nxt:
                parts.append(nxt)
            i += 1
        out[col] = " ".join(" ".join(parts).split()).strip(",. ")
    return out


def _fix_postal(code):
    """Fix the classic OCR mix-ups in a Canadian postal code, then check it.

    Format is letter-digit-letter digit-letter-digit. In the digit slots
    O is really 0; in the letter slots 0 is really O and ] is really J.
    Tesseract sometimes also inserts a stray O before the first digit of
    the second half ("L1W O0B9" for "L1W 0B9") - that 7-character read is
    repaired by trying each single-character drop until the result
    validates, so a real code is never guessed from a wrong one.
    Returns (code, ok).
    """
    if not code:
        return "", False
    compact = code.upper().replace(" ", "")
    # 7 characters: one stray character snuck in. The known failure is an
    # extra O inserted just before a digit ("L1W O0B9" for "L1W 0B9").
    # Only try dropping an O that sits where a digit belongs, and only
    # accept the result if it validates as a postal code - dropping any
    # other character can also "validate" (dropping the W from L1WO0B9
    # gives L1O 0B9, which looks valid but is wrong), so anything else
    # stays flagged REVIEW instead of being guessed.
    if len(compact) == 7:
        for i, ch in enumerate(compact):
            if ch == "O" and i + 1 < len(compact) and compact[i + 1].isdigit():
                fixed, ok = _fix_postal(compact[:i] + compact[i + 1:])
                if ok:
                    return fixed, True
        return code, False
    fixed = list(compact)
    if len(fixed) != 6:
        return code, False
    # Canadian postal code is letter-digit-letter digit-letter-digit:
    # digit slots are positions 1, 3, 5; letter slots are 0, 2, 4.
    for pos in (1, 3, 5):
        if fixed[pos] == "O":
            fixed[pos] = "0"
        elif fixed[pos] in "lI":
            fixed[pos] = "1"
    for pos in (0, 2, 4):
        if fixed[pos] == "0":
            fixed[pos] = "O"
        elif fixed[pos] == "]":
            fixed[pos] = "J"
    fixed = "".join(fixed)
    fixed = fixed[:3] + " " + fixed[3:]
    return fixed, bool(POSTAL_RE.match(fixed))


def _rescue_guest_count(pdf_path, page_no, y_top, y_bot):
    """Second-pass OCR for a Guest Count the main pass missed.

    A lone single digit ("9") is sometimes dropped entirely by the
    full-page OCR pass. Cropping just that row's Guest Count zone,
    enlarging it, and re-reading it as one line of digits only
    (PSM 7 + digits whitelist) finds it. Returns the digits, or "".
    Only called when the row has no Guest Count at all, so it can
    never overwrite a value the main pass already found.
    """
    import pymupdf
    import pytesseract
    from PIL import Image
    import io

    try:
        doc = pymupdf.open(pdf_path)
        page = doc[page_no]
        pix = page.get_pixmap(dpi=DPI)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        w, h = img.size
        x_lo, x_hi = RESCUE_GUESTS_X
        crop = img.crop((int(w * x_lo), int(h * y_top),
                         int(w * x_hi), int(h * y_bot)))
        crop = crop.resize((crop.width * 3, crop.height * 3), Image.LANCZOS)
        pytesseract.pytesseract.tesseract_cmd = _resolve_tesseract()
        text = pytesseract.image_to_string(
            crop, config="--psm 7 -c tessedit_char_whitelist=0123456789")
        digits = re.sub(r"\D", "", text or "")
        return digits if 0 < len(digits) <= 4 else ""
    except Exception:
        return ""


def parse_page(words, page_date, rescue=None):
    """Turn one page's words into a list of order dicts.

    rescue, when given, is a callable (y_top, y_bot) -> digits used
    only for rows whose Guest Count the main OCR pass missed.
    """
    # Order numbers start the rows. Sort them top to bottom.
    starts = sorted(
        (w for w in words if ORDER_RE.match(w["text"]) and w["x0"] < 0.11),
        key=lambda w: w["y0"],
    )
    # Row borders are the midpoints between neighbouring order numbers:
    # an order number sits in the middle of its row, so the midpoint is
    # very close to the printed row border. Using the order number itself
    # as the border cuts the next row's first lines into this row.
    centres = [(w["y0"] + w["y1"]) / 2 for w in starts]
    rows = []
    for i, start in enumerate(starts):
        y_top = (centres[i - 1] + centres[i]) / 2 if i > 0 else 0.0
        y_bot = (centres[i] + centres[i + 1]) / 2 if i + 1 < len(starts) else 1.0
        row = {"Date": page_date, "Order No": start["text"]}
        confs = [start["conf"]]
        for zone, (x_lo, x_hi) in ZONES.items():
            lines, conf = _zone_lines(words, x_lo, x_hi, y_top, y_bot)
            if lines:
                confs.append(conf)
            row.update(_parse_zone(lines, zone))
        # Guest Count should be a number - keep the digits if OCR added junk.
        if "Guest Count" in row:
            digits = re.sub(r"\D", "", row["Guest Count"])
            row["Guest Count"] = digits or row["Guest Count"]
        if not row.get("Guest Count") and rescue is not None:
            rescued = rescue(y_top, y_bot)
            if rescued:
                row["Guest Count"] = rescued
        # The zone parser strips trailing punctuation, which drops the
        # period in "Uber Canada Inc." - put it back (cover format only;
        # the driver format shortens this to "Uber" anyway).
        if row.get("Shipped By", "").endswith(" Inc"):
            row["Shipped By"] += "."
        if "Postal Code" in row:
            row["Postal Code"], postal_ok = _fix_postal(row["Postal Code"])
        else:
            postal_ok = True
        avg_conf = sum(confs) / len(confs) if confs else 0
        problems = []
        if avg_conf < 85:
            problems.append(f"low OCR confidence ({avg_conf:.0f}%)")
        for must in ("Event Contact", "Address", "Guest Count"):
            if not row.get(must):
                problems.append(f"missing {must}")
        if row.get("Postal Code") and not postal_ok:
            problems.append(f"postal code looks wrong ({row['Postal Code']})")
        row["Check"] = "REVIEW: " + "; ".join(problems) if problems else ""
        row["_conf"] = round(avg_conf, 1)
        rows.append(row)
    return rows


# --------------------------------------------------------------------------
# Step 3 - write the Excel file
# --------------------------------------------------------------------------


# --------------------------------------------------------------------------
# Equipment pickups from previous days' schedules
# --------------------------------------------------------------------------
# Tom's rule: upload previous days' driver-schedule .xlsx files. Rows
# already coloured red are done - ignore them. Every other (black-text)
# row becomes one equipment-pickup line in the new schedule: the whole
# row turns red, Guest Count says "Pick up", the Order # is removed and
# Notes says "Equipment Pickup". Ready / Ship / Arrival stay blank (to
# fill in); Driver and GC Sales Contact carry over from the original
# row, but Vehicle is left blank, to assign fresh. Rows for the same
# Customer + Address + Floor/Room merge into a single pickup line.

def _is_red(cell):
    """True when a cell's font colour is red (as Excel stores it).

    Red can arrive as "FFFF0000" (Excel), "FF0000", or "00FF0000"
    (openpyxl pads a 6-digit colour with a zero alpha), so only the
    last six digits are compared.
    """
    font = getattr(cell, "font", None)
    color = getattr(font, "color", None) if font else None
    if not color or getattr(color, "type", None) != "rgb":
        return False
    return str(color.rgb or "").upper()[-6:] == "FF0000"


def _row_is_red(cells):
    """True when every cell that has a value in this row is red text.

    Tom colours the whole row red, so a fully-red row means "already
    picked up". A row with no values at all is not an order - callers
    skip it before asking here.
    """
    valued = [c for c in cells if c.value not in (None, "")]
    return bool(valued) and all(_is_red(c) for c in valued)


# Tom's own schedule files do not look like the converter's output: his
# Tuesday sheet has a driver roster and rules notes above the table, the
# header row sits on row 14, and the headers themselves differ a little
# ("Floor . Room" instead of "Floor, Room", "Ship " with a trailing
# space). So the header row is found wherever it is, and header names
# are matched loosely. The old code only looked at row 1, which is why
# his real Tuesday file produced zero pickups ("no Customer column").

_HEADER_ALIASES = {
    "driver": "Driver",
    "gc sales contact": "GC Sales Contact",
    "vehicle": "Vehicle",
    "ready": "Ready",
    "ship": "Ship",
    "arrival": "Arrival",
    "customer": "Customer",
    "address": "Address",
    "floor, room": "Floor, Room",
    "floor . room": "Floor, Room",
    "floor / room": "Floor, Room",
    "floor/room": "Floor, Room",
    "floor room": "Floor, Room",
    "contact": "Contact",
    "guest count": "Guest Count",
    "order #": "Order #",
    "order no": "Order #",
    "notes": "Notes",
    "check": "Check",
}


def _find_header_row(ws, max_scan=25):
    """Find the orders-table header row in a schedule sheet.

    Returns (row_number_1_based, {canonical_name: column_index}) for
    the first row (within the first max_scan rows) that has a Customer
    column, or (None, {}) when no such row exists.
    """
    for r in range(1, min(max_scan, ws.max_row) + 1):
        mapping = {}
        for i, cell in enumerate(ws[r]):
            if isinstance(cell.value, str):
                name = _HEADER_ALIASES.get(cell.value.strip().lower())
                if name and name not in mapping:
                    mapping[name] = i
        if "Customer" in mapping:
            return r, mapping
    return None, {}


def _pickups_from_row_pairs(rows, stats, seen):
    """Pickup lines from one schedule's (row, is_red) pairs.

    Shared by pickups_from_schedules (Excel files) and the Google
    Sheet tab reader (sheet_output.py), so both sources follow the
    same rules: red rows are skipped; an order already picked up
    that same day (a red "Same day Pickup" row) is not picked up
    again; the same customer + address + floor/room is added only
    once. `seen` is the cross-file dedupe set, shared by the caller.
    """
    # Orders already picked up that same day, from this file's own
    # red "Same day Pickup" rows (see pickups_from_schedules).
    black_by_customer = {}
    for row, is_red in rows:
        if not is_red:
            cust = _dedupe_part(row.get("Customer"))
            black_by_customer[cust] = black_by_customer.get(cust, 0) + 1
    picked_by_code = set()
    picked_no_code = []
    for row, is_red in rows:
        if not is_red:
            continue
        if "same day pickup" not in str(row.get("Notes") or "").lower():
            continue
        cust = _dedupe_part(row.get("Customer"))
        code = _dedupe_part(row.get("Order #"))
        if code:
            picked_by_code.add((cust, code))
        else:
            picked_no_code.append(
                (cust, _norm_address(row.get("Address")),
                 _floor_tokens(row.get("Floor, Room"))))
    pickups = []
    for row, is_red in rows:
        stats["rows_seen"] += 1
        if is_red:
            stats["red_skipped"] += 1
            continue
        cust = _dedupe_part(row.get("Customer"))
        code = _dedupe_part(row.get("Order #"))
        if code and (cust, code) in picked_by_code:
            stats["already_picked_up"] += 1
            continue
        addr = _norm_address(row.get("Address"))
        ftok = _floor_tokens(row.get("Floor, Room"))
        suppressed = False
        for pcust, paddr, ptok in picked_no_code:
            if pcust != cust or paddr != addr:
                continue
            if _floors_compatible(ftok, ptok):
                suppressed = True
                break
            # One side has no floor written down, and this
            # customer has only one delivery in the file: there
            # is no other order it could be.
            if black_by_customer.get(cust, 0) == 1 and \
                    (not ftok or not ptok):
                suppressed = True
                break
        if suppressed:
            stats["already_picked_up"] += 1
            continue
        key = (_dedupe_part(row.get("Customer")),
               _dedupe_part(row.get("Address")),
               _dedupe_part(row.get("Floor, Room")))
        if key in seen:
            stats["duplicates_merged"] += 1
            continue
        seen.add(key)
        pickups.append({
            "Driver": row.get("Driver") or "",
            "GC Sales Contact": row.get("GC Sales Contact") or "",
            "Vehicle": "",
            "Ready": "", "Ship": "", "Arrival": "",
            "Customer": row.get("Customer") or "",
            "Address": row.get("Address") or "",
            "Floor, Room": row.get("Floor, Room") or "",
            "Contact": row.get("Contact") or "",
            "Guest Count": "Pick up",
            "Order #": "",
            "Notes": "Equipment Pickup",
            "Check": "",
        })
    return pickups


def pickups_from_schedules(paths):
    """Build equipment-pickup lines from previous days' schedule files.

    Returns (pickup_rows, stats). pickup_rows are driver-format dicts,
    already de-duplicated by (Customer, Address, Floor/Room) across all
    files, first occurrence kept. The input files are only read, never
    changed. stats counts files read, rows seen, red rows skipped and
    duplicates merged; unreadable files land in stats["errors"].

    An order already picked up on that same day is NOT picked up
    again the next day (Tom, 2026-11-17): if a file has a red row
    whose Notes says "Same day Pickup", the delivery of that same
    order in the same file is skipped. The order is matched by
    Customer + Order #; when the pickup row has no Order # (as in
    Tom's hand-built files), it is matched by Customer + Address +
    Floor/Room instead, with addresses normalised ("Ave" is
    "Avenue") and floors compared by token ("Cube" is in "CUBE
    BOARDROOM"); when one side has no floor written down, the
    match only counts if that customer has just one delivery in
    the file, so there is no other order it could be. A red
    "Equipment Pickup" row does NOT suppress anything — it belongs
    to an order from an earlier day, not to a delivery in this
    file.
    """
    from openpyxl import load_workbook

    stats = {"files": 0, "rows_seen": 0, "red_skipped": 0,
             "duplicates_merged": 0, "already_picked_up": 0,
             "pickups": 0, "errors": []}
    seen = set()
    pickups = []
    for path in paths:
        try:
            wb = load_workbook(path)
        except Exception as exc:  # noqa: BLE001 - report, keep going
            stats["errors"].append(f"{Path(path).name}: {exc}")
            continue
        ws = wb["Orders"] if "Orders" in wb.sheetnames else wb.active
        header_row, col = _find_header_row(ws)
        if header_row is None:
            stats["errors"].append(
                f"{Path(path).name}: no Customer column found, skipped")
            continue
        stats["files"] += 1
        rows = []
        for cells in ws.iter_rows(min_row=header_row + 1):
            row = {name: cells[i].value for name, i in col.items()}
            if row.get("Customer") in (None, ""):
                continue  # blank row, not an order
            rows.append((row, _row_is_red(cells)))
        pickups.extend(_pickups_from_row_pairs(rows, stats, seen))
    stats["pickups"] = len(pickups)
    return pickups, stats


def write_excel(rows, out_path, columns=None, red_rows=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    columns = columns or DRIVER_COLUMNS
    red_rows = set(red_rows or ())
    red_font = Font(color="FFFF0000")
    # The Ready column ("Ready" in the driver layout, "Food Ready"
    # in the cover layout): a cell with a time in it gets the #fbbc04
    # fill (Tom, 2026-11-17).
    ready_col = None
    for name in ("Ready", "Food Ready"):
        if name in columns:
            ready_col = columns.index(name) + 1
            break
    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    ws.append(columns)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in rows:
        ws.append([row.get(col, "") if col else None for col in columns])
    for i, col in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(i)].width = COLUMN_WIDTHS.get(col, 15)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 22
    for r in range(2, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(row=r, column=c).alignment = Alignment(
                vertical="center", wrap_text=True)
        if (r - 2) in red_rows:
            # Equipment-pickup line: the whole row's text turns red.
            for c in range(1, ws.max_column + 1):
                ws.cell(row=r, column=c).font = red_font
        if ws.cell(row=r, column=columns.index("Check") + 1).value:
            for c in range(1, ws.max_column + 1):
                ws.cell(row=r, column=c).fill = PatternFill(
                    "solid", fgColor="FFF2CC")
        if ready_col is not None:
            ready = ws.cell(row=r, column=ready_col).value
            if ready not in (None, "") and \
                    str(ready).strip().lower() != "n/a":
                # A Ready time is present: highlight just that cell.
                # This comes after the REVIEW-row fill, so the Ready
                # cell keeps #fbbc04 even on a REVIEW row.
                ws.cell(row=r, column=ready_col).fill = PatternFill(
                    "solid", fgColor="FFFBBC04")
    if "" in columns:
        # A blank column means "merge it with the column before it":
        # Contact spans J:K so long contact details fit. Merging goes
        # last, after all the writing and styling, so the merged cells
        # keep the top-left cell's font and fill (including the red
        # pickup rows and the yellow REVIEW rows).
        blank = columns.index("") + 1  # 1-based column of the blank
        for r in range(1, ws.max_row + 1):
            ws.merge_cells(start_row=r, start_column=blank - 1,
                           end_row=r, end_column=blank)
    wb.save(out_path)
    return out_path


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def convert_pdf(pdf_path):
    import pymupdf
    doc = pymupdf.open(pdf_path)
    all_rows, used_ocr = [], False
    for page_no in range(len(doc)):
        words, page_date, ocr = page_words(pdf_path, page_no)
        used_ocr = used_ocr or ocr
        rescue = (lambda y_top, y_bot, pn=page_no:
                  _rescue_guest_count(pdf_path, pn, y_top, y_bot))
        all_rows.extend(parse_page(words, page_date, rescue=rescue))
    return all_rows, used_ocr, len(doc)


def main(argv=None):
    global DPI
    ap = argparse.ArgumentParser(
        description="Convert a Catertrax Cover Sheets PDF to Excel (offline).")
    ap.add_argument("input", help="PDF file, or a folder of PDF files")
    ap.add_argument("-o", "--output", help="Output .xlsx file")
    ap.add_argument("--dpi", type=int, default=DPI, help="OCR render DPI")
    ap.add_argument("--format", choices=["driver", "cover"],
                    default=OUTPUT_FORMAT,
                    help="Excel layout: driver schedule (default) or "
                         "one column per cover-sheet field")
    ap.add_argument("--pickup", action="append", default=[],
                    metavar="SCHEDULE.xlsx",
                    help="Previous days' driver-schedule .xlsx file(s). "
                         "Black-text rows become red equipment-pickup "
                         "lines at the bottom of the new schedule "
                         "(driver format only). Repeatable.")
    args = ap.parse_args(argv)

    DPI = args.dpi

    src = Path(args.input)
    pdfs = sorted(src.glob("*.pdf")) if src.is_dir() else [src]
    if not pdfs or not all(p.exists() for p in pdfs):
        print(f"ERROR: no PDF found at {src}", file=sys.stderr)
        return 1

    out = Path(args.output) if args.output else None
    rows, used_ocr, pages = [], False, 0
    for pdf in pdfs:
        r, ocr, n = convert_pdf(pdf)
        print(f"{pdf.name}: {n} page(s), {len(r)} order(s) "
              f"({'OCR' if ocr else 'text'} mode)")
        rows.extend(r)
        used_ocr = used_ocr or ocr
        pages += n

    if out is None:
        stem = pdfs[0].stem if len(pdfs) == 1 else "cover_sheets"
        if args.format == "driver":
            sheet_date = rows[0].get("Date", "") if rows else ""
            out = Path(driver_schedule_name(sheet_date, stem))
        else:
            out = Path(stem + ".xlsx")

    if args.format == "driver":
        out_rows = [to_driver_row(r) for r in rows]
        columns = DRIVER_COLUMNS
    else:
        out_rows = rows
        columns = COVER_COLUMNS
    red_rows = set()
    if args.pickup:
        if args.format != "driver":
            print("NOTE: --pickup only applies to driver format, ignored "
                  "for cover format.")
        else:
            pickups, stats = pickups_from_schedules(args.pickup)
            red_rows = set(range(len(out_rows),
                                 len(out_rows) + len(pickups)))
            out_rows.extend(pickups)
            print(f"Pickups: {stats['pickups']} line(s) from "
                  f"{stats['files']} previous schedule(s) "
                  f"({stats['red_skipped']} red row(s) skipped, "
                  f"{stats['duplicates_merged']} duplicate(s) merged)")
            for err in stats["errors"]:
                print(f"  pickup warning: {err}")
    write_excel(out_rows, out, columns, red_rows=red_rows)
    flagged = sum(1 for r in rows if r.get("Check"))
    print(f"\nDone: {len(rows)} orders from {pages} page(s) -> {out}")
    print(f"Format: {args.format} schedule")
    print(f"Mode: {'OCR (image PDF)' if used_ocr else 'text PDF'}")
    if flagged:
        print(f"ATTENTION: {flagged} row(s) flagged REVIEW in the Check "
              f"column - please check those cells before using the sheet.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
