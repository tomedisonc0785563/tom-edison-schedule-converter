#!/usr/bin/env python3
"""
invoices_to_schedule.py — Catertrax "print all invoices" page source -> Driver's Schedule.

Input:  the saved page source (view-source) of
        gourmetcuisine.catertrax.com/shopa/print_all_invoices.asp?type=invoices&date=MM/DD/YYYY
        i.e. one HTML file holding every invoice for one day.
        A file saved from the view-source tab itself (Chrome's
        wrapper page with line numbers) is accepted too — it is
        unwrapped back to the raw source first (2026-11-19:
        the Nov 20 file arrived in that form, and its "Order
        Name:" label carries a non-breaking space, which the
        text reader now normalises).
Output: a Driver's Schedule .xlsx in Tom's format (the same layout as
        Drivers_new_schedule_output_format.xlsx for Tue 2026-11-17):
        sheet "MMDD Weekday", header row 14, data from row 16,
        Driver (A) and Vehicle (C) left blank to fill in by hand.

Rules learned from the 2026-11-17 pair (input HTML + Tom's output file).
See README.md "Invoices page source -> schedule" and
~/workspace/cover-sheet-converter/INVOICES_MAPPING.md for the full table.

  * One invoice = one delivery row, sorted by Food Ready, then Ship,
    then Arrival, then Order #.
  * Order # and Customer come from the Day Number when it carries
    a code, else from the Order Name (e.g. "TUE #18 PALO ALTO
    NETWORKS" -> code 18, customer "PALO ALTO NETWORKS"). PALO
    ALTO's Order Name says #25 but its Day Number says #18, and
    Tom's file uses 18 — the Day Number is the authority. The Day
    Number is missing the code for SNAPCHAT AM, SNAP SALAD and
    CUBE, so those fall back to the Order Name. Trailing meal words
    / AM / PM are trimmed from the end of the customer text only
    (SALAD, FRUIT, LUNCH, BREAKFAST, DINNER, BRUNCH, SNACK,
    COFFEE, G&G, AM, PM) — so "UBER SALAD" -> "UBER" but
    "UBER LUNCH party smart day" stays whole, because "day" is
    the last word.
  * Contact = "Event Contact - Contact Phone", phone copied verbatim
    from the invoice (spacing/punctuation as printed).
  * GC Sales Contact = Sales Person. Blank in the invoice -> blank
    in the schedule (flagged REVIEW).
  * Address = the Delivery/Pickup address (2nd Address in the
    invoice). For On-Site Delivery there is no delivery address, so
    the Gourmet address "325 Front St W" is used (CUBE, 2026-11-17).
  * Floor/Room = Floor and Room # joined with ", " (whichever exist).
  * Times: Food Ready / Ship Time / Arrival Time. "N/A" is written
    into the schedule as "N/A" (Tom, 2026-11-16), not left blank.
  * Sales Person blank in the invoice: use the temporary stand-in
    for that customer if one is known (STRIPE -> Avnaaz, temporary,
    per Tom 2026-11-16); otherwise leave blank and flag REVIEW.
  * Floor/Room blank in the invoice: use the known floor for that
    address if one is known (3015 Convair Dr -> floor 2, per Tom
    2026-11-16).
  * Notes is one value, by priority (Tom, 2026-11-16):
      - "Setup" / "Set Up" in the LAST section (Delivery Charge)
        -> "Order Set Up"
      - else the word "Staff" mentioned anywhere in the invoice
        -> "Staff on site"
      - else -> "Equipment Pick Up"
    Order Set Up has higher priority than Staff on site: an order
    with both gets "Order Set Up", not both. Any mention of Staff
    counts, even with other words around it ("Service Staff
    Rates") — the old rule needed a line reading exactly
    "Service Staff" and missed the Wed #10 YYZ14 invoice.
    "Staff Meals" is food (e.g. "Uber Staff Meals") and does
    not count.
    (2026-11-17: only YYZ14 #13 has staff, Bartender x 1,
     3:30-7:00 pm — and it also has Setup, so its Notes is
     "Order Set Up".)
  * Same-day pickup = a SEPARATE red entry after the delivery rows:
      - the Delivery Charge description mentions "Same Day"
        (e.g. "Delivery, Setup and Pickup (Same Day)",
         "Same Day Pick Up 2:00 pm", "Pick Up Same Day 2:30 PM",
         "Delivery, Setup and Pickup (4-5PM, ...)") -> one pickup
        entry, Arrival = the pickup time in that text (for a range
        such as 4-5PM, the start time). If no time is stated the
        Arrival is left blank and flagged REVIEW.
      - Guest Count "Pick up", Notes "Same day Pickup",
        Ready blank, Ship = Arrival minus 30 minutes (Tom,
        2026-11-16: C.D.Howe's pickup Ship 2:00 pm is its Arrival
        2:30 pm minus 30 minutes), Order # = the day code, and
        Customer / Address / Floor,Room / Contact / GC Sales
        Contact copied from the delivery row. Whole row in red.
        A pickup-only invoice (SNAP Equip Pick Up) keeps Ship
        blank — it has no delivery to ship from.
      - If no pickup time is stated ("(Same Day)" only): the pickup
        happens when the driver goes back to the same place for
        another delivery — Arrival = the Arrival time of the next
        delivery to the same address after this order's own Arrival
        (Tom, 2026-11-16). E.g. COMPASS HO #27's pickup is 10:45,
        the Arrival of COMPASS HO #24 at the same 1 Prologis Blvd.
        If there is no later delivery to that address, Arrival is
        left blank and flagged REVIEW.
      - "Next Day Pickup" is NOT a same-day pickup (AFFIRM,
        2026-11-17) — it belongs to the next day's schedule.
  * The Notes cell is filled light yellow when it says "Same day
    Pickup" or "Order Set Up" — Tom, 2026-11-16.
        A Pickup with no time at all ("Delivery and Pickup",
        "Delivery, Setup and Pickup") also gets no entry.
        CUBE is caught by the second part of the rule: its text
        has no "Same Day", but it mentions Pickup with a time
        ("(4-5PM, depending when they are out of the room)").
        The spelling "Pick Up" (two words) counts the same way:
        ONTARIO #13 on 2026-11-24 says "Pick Up - 4:15pm" and
        was missed until the check matched both spellings.
  * Pickup-only invoices (Food Ready AND Ship Time both "N/A",
    e.g. SNAP Equip Pick Up 2026-11-17) are NOT delivery rows:
    they become one red pickup entry, Arrival = Arrival Time,
    Order # blank, Notes "Same day Pickup".
  * Excluded entirely: invoices whose Event Contact is the
    Gourmet's own "Innovation Cafe" with Gourmet's own phone
    (UGG, 2026-11-17 — an internal on-site order, no driver needed).
    CUBE is also On-Site but has a real external contact, so it
    IS included.

Anything the HTML cannot explain is flagged in column O (REVIEW)
and listed in the run report — never silently invented. Known
2026-11-17 cases: C.D.Howe has no delivery row in Tom's file but
the HTML has a full delivery (it IS included here); OXFORD #17/#18
have a 12:30 pm same-day pickup in the HTML but no pickup entry
in Tom's file (they ARE included here); Tom's file also has
pickup entries for McCalls and Stripe that have no source in
this HTML (they are NOT generated here).

Stdlib only (plus openpyxl, already a converter dependency) so the
script runs in the same .venv / PyInstaller build as convert.py.

Run it from the window app (app.py, v1.2): pick "Invoices page
source", choose the .html, optionally add previous days' schedule
files, click Submit. Or from the command line:
    python invoices_to_schedule.py <invoices.html>
        [-o out.xlsx] [--pickup yesterday.xlsx ...]
"""

import argparse
import re
import sys
from datetime import datetime, time, timedelta
from html.parser import HTMLParser

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill
except ImportError:  # pragma: no cover
    openpyxl = None

GOURMET_ADDRESS = "325 Front St W"
GOURMET_PHONE = "416-461-5890"
INTERNAL_CONTACT = "Innovation Cafe"

# Sales Person is blank in the invoice for STRIPE PM on 2026-11-17.
# Tom, 2026-11-16: STRIPE's sales person is TEMPORARILY Avnaaz —
# remove this entry when it changes back.
TEMP_SALES = {"STRIPE": "Avnaaz"}

# Floor Tom knows for a location when the invoice lists none.
# Tom, 2026-11-16: 3015 Convair Dr is always floor 2.
LOCATION_FLOOR = {"3015 Convair Dr": 2}

MEAL_WORDS = {
    "SALAD", "FRUIT", "LUNCH", "BREAKFAST", "DINNER",
    "BRUNCH", "SNACK", "COFFEE", "G&G", "AM", "PM",
}

TIME_FMT = "h:mm am/pm"
HEADER_FILL = PatternFill("solid", fgColor="FF999999")
BLUE_FILL = PatternFill("solid", fgColor="FF5B95F9")
# Light yellow for the Notes cell when it says "Same day Pickup" or
# "Order Set Up" (Tom, 2026-11-16) — same yellow the cover converter
# uses for REVIEW rows.
NOTE_FILL = PatternFill("solid", fgColor="FFF2CC")
# Ready time present: Tom, 2026-11-17 — exactly #fbbc04.
READY_FILL = PatternFill("solid", fgColor="FFFBBC04")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FF000000")
HEADER_FONT_RED = Font(name="Arial", size=10, bold=True, color="FFFF0000")
BODY_FONT = Font(name="Arial", size=10, color="FF000000")
RED_FONT = Font(name="Arial", size=10, color="FFFF0000")
# The time columns (Ready / Ship / Arrival) are bold — Tom,
# 2026-11-16. In his file the times were the only bold body text.
TIME_FONT = Font(name="Arial", size=10, bold=True, color="FF000000")
RED_TIME_FONT = Font(name="Arial", size=10, bold=True,
                     color="FFFF0000")
WHITE_FONT = Font(name="Arial", size=10, color="FFFFFFFF")

COL_WIDTHS = {
    "A": 16.38, "B": 16.5, "D": 8.0, "F": 8.75, "G": 27.5,
    "H": 34.5, "I": 35.88, "J": 36.13, "K": 11.0, "L": 19.25,
    "M": 9.38, "N": 34.5, "O": 34.5,
}

# Header row 14, exactly as in Tom's file (note the trailing spaces).
HEADERS = [
    None, "GC Sales Contact", None, "Ready", "Ship ", "Arrival ",
    "Customer", "Address", "Floor . Room", "Contact ", None,
    "Guest Count", "Order #", "Notes", None, None,
]


class _TextLines(HTMLParser):
    """Collect the page's text nodes, one per line (like
    BeautifulSoup's get_text('\\n'))."""

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.lines = []

    def handle_data(self, data):
        # Collapse every run of whitespace (including the non-breaking
        # space Catertrax puts in "Order&nbsp; Name:") to one space:
        # otherwise a label reads "Order  Name:" and no invoice is found.
        text = re.sub(r"\s+", " ", data.replace("\xa0", " ")).strip()
        if text:
            self.lines.append(text)

    def handle_starttag(self, tag, attrs):
        if tag == "br":
            self.lines.append("")


class _ViewSourceLines(HTMLParser):
    """Unwrap a Chrome view-source page back to the raw source.

    Saving the view-source tab itself (instead of the page source)
    produces a wrapper document whose <td class="line-content">
    cells hold one original source line each, HTML-escaped and
    split by syntax-highlight spans. Rebuild the original lines,
    one per table row.
    """

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.lines = []
        self._in_content = False
        self._buf = []

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self._buf = []
        if tag == "td" and dict(attrs).get("class") == "line-content":
            self._in_content = True

    def handle_endtag(self, tag):
        if tag == "td" and self._in_content:
            self._in_content = False
        if tag == "tr":
            self.lines.append("".join(self._buf))

    def handle_data(self, data):
        if self._in_content:
            self._buf.append(data)


def html_to_lines(path):
    with open(path, encoding="utf-8", errors="ignore") as fh:
        text = fh.read()
    if "line-content" in text and "line-number" in text:
        # Chrome view-source wrapper, not the raw page source.
        unwrapper = _ViewSourceLines()
        unwrapper.feed(text)
        text = "\n".join(unwrapper.lines)
    parser = _TextLines()
    parser.feed(text)
    return [line for line in parser.lines if line.strip()]


def _get(seg, label):
    """Value on the line after a label line, or None."""
    for i, line in enumerate(seg):
        if line == label and i + 1 < len(seg):
            return seg[i + 1]
    return None


def _get_all(seg, label):
    return [seg[i + 1] for i, line in enumerate(seg)
            if line == label and i + 1 < len(seg)]


def parse_time(text):
    """'5:45 AM' / '3:00 PM' -> datetime.time; 'N/A'/None -> None."""
    if not text:
        return None
    text = text.strip()
    if text.upper() == "N/A":
        return None
    m = re.match(r"(\d{1,2}):(\d{2})\s*([AaPp][Mm])$", text)
    if not m:
        return None
    hour, minute, ampm = int(m.group(1)), int(m.group(2)), m.group(3).upper()
    if ampm == "PM" and hour != 12:
        hour += 12
    if ampm == "AM" and hour == 12:
        hour = 0
    return time(hour, minute)


def parse_pickup_time(dc_text):
    """First pickup time in a Delivery Charge description, or None.

    Handles 'Same Day at 3pm', 'SAME DAY Pickup 6:30 pm',
    'Pick Up Same Day 2:30 PM', '(12:30pm - Same Day)' and
    ranges such as '(4-5PM, ...)' -> 4:00 PM (start of range).
    """
    if not dc_text:
        return None
    m = re.search(r"(\d{1,2})\s*-\s*(\d{1,2})\s*([AaPp][Mm])", dc_text)
    if m:
        return parse_time(f"{m.group(1)}:00 {m.group(3)}")
    m = re.search(r"(\d{1,2})(?::(\d{2}))?\s*([AaPp][Mm])", dc_text)
    if m:
        minute = m.group(2) or "00"
        return parse_time(f"{m.group(1)}:{minute} {m.group(3)}")
    return None


def parse_order_name(order_name):
    """'TUE #18 PALO ALTO NETWORKS' -> ('18', 'PALO ALTO NETWORKS').

    The code is the token after '#'; the customer text is everything
    after it, with trailing meal words / AM / PM trimmed from the
    END only.
    """
    if not order_name:
        return None, None
    m = re.match(r"^.*?#\s*(\d+[A-Za-z]?)\s+(.*)$", order_name.strip())
    if not m:
        return None, order_name.strip()
    code, rest = m.group(1), m.group(2).strip()
    words = rest.split()
    while words and words[-1].upper().rstrip(".") in MEAL_WORDS:
        words.pop()
    return code, " ".join(words)


def parse_day_code(day_number, order_name):
    """Order # and Customer, from the Day Number when it carries a
    code, else from the Order Name.

    Tom, 2026-11-16 (via his Nov 17 file): the Day Number is the
    authority — PALO ALTO's Day Number says #18 while its Order Name
    says #25, and his file uses 18. The Day Number is missing the
    code entirely for some orders (SNAPCHAT AM, SNAP SALAD, CUBE),
    so those fall back to the Order Name.
    A code is digits with at most one trailing letter (18, 1A);
    "TUE # SNAPCHAT AM" and "TUES #    CUBE" carry no code.
    """
    for text in (day_number, order_name):
        code, customer = parse_order_name(text)
        if code is not None:
            return code, customer
    return None, (day_number or order_name or "").strip()


def _order_code_value(code):
    if code is None:
        return None
    return int(code) if code.isdigit() else code


def _delivery_charge_text(seg):
    """Description lines of the DELIVERY CHARGE section, joined.

    In the page text this section reads: 'DELIVERY CHARGE', 'Qty.',
    'Price', 'Ext.', then the description lines, then
    'Delivery Charges Based on Zone' / 'Checked By:' / 'Order Summary'.
    """
    for i, line in enumerate(seg):
        if line == "DELIVERY CHARGE":
            parts = []
            for nxt in seg[i + 1:]:
                if nxt in ("Qty.", "Price", "Ext."):
                    continue
                if (nxt.startswith("Delivery Charges Based")
                        or nxt.startswith("Checked By:")
                        or nxt == "Order Summary"
                        or nxt.startswith("For all delivery")):
                    break
                parts.append(nxt)
            return " ".join(parts).strip() or None
    return None


_STAFF_ROLE = re.compile(
    r"\b(Bartender|Server|Concierge|Chef|Cook|Dishwasher|"
    r"Coat Check Attendant)\s*x\s*\d+", re.IGNORECASE)


def _staff_detail(seg):
    """'Bartender x 1, 3:30 pm - 7:00 pm' if service staff are
    booked in this invoice, 'Staff mentioned' if the word Staff
    appears at all, else None.

    Tom, 2026-11-16: any mention of the word Staff counts, even
    with other words around it ("Service Staff Rates" on the Wed
    #10 YYZ14 invoice) — the old rule needed a line reading exactly
    "Service Staff" and missed it. "Staff Meals" is food (e.g.
    "Uber Staff Meals"), not staff, and does not count.
    """
    lines = [line for line in seg
             if not re.search(r"staff meals?\b", line, re.IGNORECASE)]
    text = " ".join(lines)
    if not re.search(r"\bstaff\b", text, re.IGNORECASE):
        return None
    m = _STAFF_ROLE.search(text)
    if m:
        detail = m.group(0)
        tm = re.search(
            r"(\d{1,2}:\d{2}\s*[ap]m\s*-\s*\d{1,2}:\d{2}\s*[ap]m)",
            text[m.end():m.end() + 60], re.IGNORECASE)
        if tm:
            detail += ", " + tm.group(1)
        return detail
    return "Staff mentioned"


def parse_invoices(path):
    """Parse the invoices page source into one record per invoice."""
    lines = html_to_lines(path)
    starts = [i for i, line in enumerate(lines) if line == "Order Name:"]
    if not starts:
        raise ValueError("No invoices found: no 'Order Name:' in " + path)

    day = None
    for line in lines:
        m = re.match(r"Invoices for (\d{1,2})/(\d{1,2})/(\d{4})", line)
        if m:
            day = datetime(int(m.group(3)), int(m.group(1)),
                           int(m.group(2))).date()
            break

    records = []
    for k, s in enumerate(starts):
        end = starts[k + 1] if k + 1 < len(starts) else len(lines)
        seg = lines[s:end]
        order_name = seg[1] if len(seg) > 1 else None
        day_number = _get(seg, "Day Number:")
        code, customer = parse_day_code(day_number, order_name)
        addrs = _get_all(seg, "Address:")
        postals = _get_all(seg, "Postal Code:")
        method = _get("seg", "Method:") if False else _get(seg, "Method:")
        dc = _delivery_charge_text(seg)
        floor = _get(seg, "Floor:")
        room = _get(seg, "Room #:")
        floor_room = ", ".join(p for p in (floor, room) if p) or None
        contact = _get(seg, "Event Contact:")
        contact_phone = _get(seg, "Contact Phone:")
        records.append({
            "order_name": order_name,
            "code": code,
            "customer": customer,
            "invoice": next((l for l in seg if l.startswith("INVOICE")), None),
            "day_number": _get(seg, "Day Number:"),
            "sales": _get(seg, "Sales Person:"),
            "guest": _get(seg, "Guest Count:"),
            "ready": parse_time(_get(seg, "Food Ready:")),
            "ship": parse_time(_get(seg, "Ship Time:")),
            "arrival": parse_time(_get(seg, "Arrival Time:")),
            "ready_raw": _get(seg, "Food Ready:"),
            "ship_raw": _get(seg, "Ship Time:"),
            "arrival_raw": _get(seg, "Arrival Time:"),
            "event_contact": contact,
            "contact_phone": contact_phone,
            "contact": (f"{contact} - {contact_phone}"
                        if contact and contact_phone else contact),
            "method": method,
            "address_customer": addrs[0] if addrs else None,
            "address_delivery": addrs[1] if len(addrs) > 1 else None,
            "postal_delivery": postals[1] if len(postals) > 1 else None,
            "postal_customer": postals[0] if postals else None,
            "floor": floor,
            "room": room,
            "floor_room": floor_room,
            "delivery_charge": dc,
            "staff": _staff_detail(seg),
        })
    return day, records


def _floor_room_value(floor_room):
    """Pure-number floor/room stays numeric in Excel, like Tom's file."""
    if floor_room is None:
        return None
    if isinstance(floor_room, bool):
        return floor_room
    if isinstance(floor_room, int):
        return floor_room
    if isinstance(floor_room, float):
        return int(floor_room) if floor_room.is_integer() else floor_room
    text = str(floor_room)
    return int(text) if text.isdigit() else text


def _dedupe_part(value):
    """Normalise one part of a pickup dedupe key ("10.0" == "10")."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip().lower()


def _time_or_na(raw, parsed):
    """A time, or the literal text "N/A" if the invoice says so."""
    if parsed is not None:
        return parsed
    if raw and raw.strip().upper() == "N/A":
        return "N/A"
    return None


def _sort_time(value):
    return value if isinstance(value, time) else time(0, 0)


def _sales_for(rec, applied):
    if rec["sales"]:
        return rec["sales"]
    stand_in = TEMP_SALES.get((rec["customer"] or "").upper())
    if stand_in:
        applied.append(
            f"Sales Person blank in invoice — used temporary stand-in "
            f"{stand_in} for {rec['customer']} #{rec['code']}")
        return stand_in
    return None


def _floor_room_for(rec, address, applied):
    if rec["floor_room"]:
        return _floor_room_value(rec["floor_room"])
    for known_addr, floor in LOCATION_FLOOR.items():
        if address and address.strip().lower() == known_addr.lower():
            applied.append(
                f"Floor/Room blank in invoice — used known floor {floor} "
                f"for {address} ({rec['customer']} #{rec['code']})")
            return floor
    return None


def _later_delivery_arrival(rec, address, deliveries):
    """Arrival of the next delivery to the same address after this
    order's own Arrival — the pickup time when the invoice states
    a same-day pickup but no time (Tom, 2026-11-16)."""
    own = rec["arrival"]
    if own is None or not address:
        return None
    later = [d["arrival"] for d in deliveries
             if d["address"] == address
             and d["order"] != _order_code_value(rec["code"])
             and isinstance(d["arrival"], time)
             and d["arrival"] > own]
    return min(later) if later else None


def build_rows(day, records):
    """Return (delivery_rows, pickup_rows, applied_notes, excluded).

    Each row is a dict with the schedule columns plus 'review'.
    'applied_notes' lists the rules Tom confirmed that filled a
    blank in the invoice (temporary sales person, known floor,
    later-delivery pickup time) — printed in the run report.
    """
    deliveries, pickups, applied, excluded = [], [], [], []
    delivery_recs = []

    for rec in records:
        # Pickup-only invoice: nothing to deliver, only a pickup.
        if rec["ready"] is None and rec["ship"] is None:
            if rec["ready_raw"] and rec["ready_raw"].upper() == "N/A":
                pickups.append(_pickup_row(rec, None, pickup_only=True))
                continue
        # Internal on-site order: no driver needed.
        if (rec["event_contact"] == INTERNAL_CONTACT
                and rec["contact_phone"] == GOURMET_PHONE):
            excluded.append((rec, "internal on-site order (Innovation Cafe, "
                             "Gourmet's own phone) — no driver needed"))
            continue
        delivery_recs.append(rec)

        review = []
        sales = _sales_for(rec, applied)
        if not sales:
            review.append("Sales Person blank in invoice")
        if rec["method"] == "On-Site Delivery":
            address = GOURMET_ADDRESS
            review.append("Delivery address not listed — used Gourmet address")
        elif rec["address_delivery"]:
            address = rec["address_delivery"]
        else:
            address = rec["address_customer"]
        if rec["postal_delivery"]:
            if not re.match(r"^[A-Z]\d[A-Z] \d[A-Z]\d$",
                            rec["postal_delivery"]):
                review.append(
                    f"Postal code looks wrong ({rec['postal_delivery']})")

        notes = _notes_for(rec)
        deliveries.append({
            "driver": None,
            "sales": sales,
            "ready": _time_or_na(rec["ready_raw"], rec["ready"]),
            "ship": _time_or_na(rec["ship_raw"], rec["ship"]),
            "arrival": _time_or_na(rec["arrival_raw"], rec["arrival"]),
            "customer": rec["customer"], "address": address,
            "floor_room": _floor_room_for(rec, address, applied),
            "contact": rec["contact"],
            "guest": int(rec["guest"]) if rec["guest"] and
                     rec["guest"].isdigit() else rec["guest"],
            "order": _order_code_value(rec["code"]),
            "notes": notes,
            "review": "; ".join(review) if review else None,
            "record": rec,
        })

    # Same-day pickups, after all deliveries are known (a pickup with
    # no stated time needs the next delivery to the same address).
    for rec in delivery_recs:
        dc = rec["delivery_charge"] or ""
        dc_low = dc.lower()
        if not ("same day" in dc_low
                or (("pickup" in dc_low or "pick up" in dc_low)
                    and "next day" not in dc_low
                    and parse_pickup_time(dc) is not None)):
            continue
        pickup_time = parse_pickup_time(dc)
        if pickup_time is None:
            address = (GOURMET_ADDRESS if rec["method"] == "On-Site Delivery"
                       else rec["address_delivery"] or rec["address_customer"])
            pickup_time = _later_delivery_arrival(rec, address, deliveries)
            if pickup_time is not None:
                applied.append(
                    f"Same-day pickup time not stated — used next delivery "
                    f"to {address}: {pickup_time.strftime('%-I:%M %p')} "
                    f"({rec['customer']} #{rec['code']})")
        prow = _pickup_row(rec, pickup_time)
        if pickup_time is None:
            prow["review"] = ("Same-day pickup time not stated "
                              "in invoice, and no later delivery to "
                              "the same address")
        pickups.append(prow)

    deliveries.sort(key=lambda r: (
        _sort_time(r["ready"]), _sort_time(r["ship"]),
        _sort_time(r["arrival"]), str(r["order"] or "")))
    pickups.sort(key=lambda r: (
        r["arrival"] is None, _sort_time(r["arrival"]),
        str(r["customer"] or "")))
    return deliveries, pickups, applied, excluded


def _notes_for(rec):
    """The Notes column is one value, by priority (Tom, 2026-11-16):
    "Order Set Up" if Setup is mentioned in the last section
    (Delivery Charge), else "Staff on site" if the word Staff is
    mentioned anywhere in the invoice, else "Equipment Pick Up".
    Order Set Up has higher priority than Staff on site — an order
    with both gets "Order Set Up", not both."""
    dc = (rec["delivery_charge"] or "").lower().replace(" ", "")
    if "setup" in dc:
        return "Order Set Up"
    if rec["staff"]:
        return "Staff on site"
    return "Equipment Pick Up"


def _pickup_row(rec, pickup_time, pickup_only=False):
    if pickup_only:
        arrival = rec["arrival"]
        ship = None
        order = None
        address = (rec["address_delivery"] or rec["address_customer"])
    else:
        arrival = pickup_time
        # Ship = Arrival minus 30 minutes (Tom, 2026-11-16).
        ship = ((datetime.combine(datetime.min.date(), pickup_time)
                 - timedelta(minutes=30)).time()
                if pickup_time is not None else None)
        order = _order_code_value(rec["code"])
        if rec["method"] == "On-Site Delivery":
            address = GOURMET_ADDRESS
        else:
            address = (rec["address_delivery"] or rec["address_customer"])
    return {
        "driver": None,
        "sales": rec["sales"],
        "ready": None, "ship": ship, "arrival": arrival,
        "customer": rec["customer"], "address": address,
        "floor_room": _floor_room_value(rec["floor_room"]),
        "contact": rec["contact"],
        "guest": "Pick up",
        "order": order,
        "notes": "Same day Pickup",
        "review": None,
        "pickup": True,
        "record": rec,
    }


def previous_day_pickups(paths, existing_pickups=None):
    """Equipment-pickup lines from previous days' schedule files.

    The same reader as the cover-sheet converter (convert.py):
    black rows become red pickup lines, rows already red are
    skipped, and the same customer + address + floor/room is added
    only once. An order already picked up on that same day is NOT
    picked up again the next day (Tom, 2026-11-17): a red "Same day
    Pickup" row in the file suppresses its own delivery row. The
    lines are also de-duplicated against the same-day pickups
    already made from the invoices, so an order is never picked up
    twice. Returns (pickup_rows, stats).
    The input files are only read, never changed.
    """
    import convert  # lazy: keeps this script usable without the OCR stack

    rows, stats = convert.pickups_from_schedules(paths)
    return previous_day_pickups_from_rows(rows, stats, existing_pickups)


def previous_day_pickups_from_rows(rows, stats, existing_pickups=None):
    """Map cover-format pickup rows (as read by convert) into
    invoices-schedule rows, de-duplicated against the same-day
    pickups already made from the invoices. Shared by
    previous_day_pickups (Excel files) and the Google Sheet tab
    reader (sheet_output.py), so both sources end up as the same
    red "Equipment Pickup" lines."""
    seen = set()
    for r in existing_pickups or []:
        seen.add((_dedupe_part(r.get("customer")),
                  _dedupe_part(r.get("address")),
                  _dedupe_part(r.get("floor_room"))))
    pickups = []
    for row in rows:
        key = (_dedupe_part(row.get("Customer")),
               _dedupe_part(row.get("Address")),
               _dedupe_part(row.get("Floor, Room")))
        if key in seen:
            stats["duplicates_merged"] += 1
            continue
        seen.add(key)
        pickups.append({
            "driver": row.get("Driver") or None,
            "sales": row.get("GC Sales Contact") or "",
            "ready": None, "ship": None, "arrival": None,
            "customer": row.get("Customer") or "",
            "address": row.get("Address") or "",
            "floor_room": _floor_room_value(row.get("Floor, Room")),
            "contact": row.get("Contact") or "",
            "guest": "Pick up",
            "order": None,
            "notes": "Equipment Pickup",
            "review": None,
            "pickup": True,
            "record": None,
        })
    stats["pickups"] = len(pickups)
    return pickups, stats


def sheet_name_for(day):
    return day.strftime("%m%d") + " " + day.strftime("%A")


def write_schedule(day, deliveries, pickups, out_path,
                   extra_pickups=None):
    """Write the schedule: deliveries, then same-day pickups from
    the invoices, then pickup lines from previous days' schedules
    (extra_pickups) — all pickup lines in red, at the bottom."""
    if openpyxl is None:
        raise ImportError("openpyxl is required (see requirements.txt)")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name_for(day)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for col, width in COL_WIDTHS.items():
        ws.column_dimensions[col].width = width

    # Top band, as in Tom's file: blue band A1:N1, "Rules and Conditions" O1.
    ws.merge_cells("A1:N1")
    for c in range(1, 15):
        ws.cell(1, c).fill = BLUE_FILL
        ws.cell(1, c).font = WHITE_FONT
    ws.merge_cells("O1:P1")
    ws["O1"] = "Rules and Conditions"
    ws["O1"].font = WHITE_FONT
    ws.row_dimensions[1].height = 20.25

    # Header row 14.
    for c, title in enumerate(HEADERS, start=1):
        cell = ws.cell(14, c)
        cell.value = title
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT_RED if c in (8, 9) else HEADER_FONT
    ws.merge_cells("J14:K14")

    rows = deliveries + pickups + list(extra_pickups or [])
    row_no = 16
    for r in rows:
        is_pickup = bool(r.get("pickup"))
        font = RED_FONT if is_pickup else BODY_FONT
        values = [
            r.get("driver"), r["sales"], None, r["ready"], r["ship"],
            r["arrival"],
            r["customer"], r["address"], r["floor_room"], r["contact"],
            None, r["guest"], r["order"], r["notes"],
            r.get("review"), None,
        ]
        for c, value in enumerate(values, start=1):
            cell = ws.cell(row_no, c)
            cell.value = value
            if c in (4, 5, 6):
                # Time columns: Arial 10, bold.
                cell.font = RED_TIME_FONT if is_pickup else TIME_FONT
            else:
                cell.font = (BODY_FONT if c == 15 and r.get("review")
                             else font)
            if c in (4, 5, 6) and isinstance(value, time):
                cell.number_format = TIME_FMT
            if c == 14 and isinstance(value, str) and (
                    value == "Same day Pickup"
                    or value.startswith("Order Set Up")):
                # Notes worth a glance: same-day pickup, or an order
                # that needs setting up (incl. "Order Set Up; Staff
                # on site"). Light yellow, just that one cell.
                cell.fill = NOTE_FILL
            if c == 4 and isinstance(value, time):
                # A Ready time is present: highlight it (Tom,
                # 2026-11-17). "N/A" is text, not a time, and
                # pickup rows have a blank Ready, so neither is
                # filled.
                cell.fill = READY_FILL
        ws.merge_cells(f"J{row_no}:K{row_no}")
        row_no += 1

    last = row_no - 1
    ws.merge_cells("A15:N15")
    ws.merge_cells(f"A{last + 1}:N{last + 1}")
    ws.row_dimensions[15].height = 11.25
    ws.freeze_panes = "A15"
    ws.auto_filter.ref = f"A15:P{last}"
    wb.save(out_path)
    return out_path


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Build a Driver's Schedule from a Catertrax "
                    "'print all invoices' page source.")
    ap.add_argument("html", help="saved invoices page source (.html)")
    ap.add_argument("-o", "--output",
                    help="output .xlsx (default: Driver's Schedule "
                         "R-A - MMDD Weekday.xlsx next to the input)")
    ap.add_argument("--pickup", action="append", default=[],
                    metavar="SCHEDULE.XLSX",
                    help="previous days' schedule file(s): their orders "
                         "become extra red pickup lines at the bottom "
                         "(repeatable)")
    ap.add_argument("--sheet", action="store_true",
                    help="write the schedule as a new tab in the Google "
                         "Sheet instead of an .xlsx file (needs "
                         "credentials.json — see GOOGLE_SHEETS_SETUP.md)")
    args = ap.parse_args(argv)
    day, records = parse_invoices(args.html)
    if day is None:
        raise SystemExit("Could not find the invoice date "
                         "('Invoices for MM/DD/YYYY') in the page source.")
    deliveries, pickups, applied, excluded = build_rows(day, records)
    extra_pickups, pickup_stats = [], None
    if args.pickup:
        extra_pickups, pickup_stats = previous_day_pickups(
            args.pickup, pickups)
    if args.sheet:
        import sheet_output
        result = sheet_output.write_schedule_to_sheet(
            day, deliveries, pickups, extra_pickups=extra_pickups)
        out = f"Google Sheet tab '{result['title']}'"
    else:
        out = args.output or (
            f"Driver's Schedule R-A - {sheet_name_for(day)}.xlsx")
        write_schedule(day, deliveries, pickups, out,
                       extra_pickups=extra_pickups)
    print(f"{len(records)} invoices for {day.strftime('%A, %B %d, %Y')}")
    print(f"{len(deliveries)} delivery rows, {len(pickups)} pickup rows "
          f"-> {out}")
    for note in applied:
        print(f"APPLIED {note}")
    if pickup_stats is not None:
        print(f"Previous schedules: {pickup_stats['pickups']} pickup "
              f"line(s) added from {pickup_stats['files']} file(s) "
              f"({pickup_stats['red_skipped']} red row(s) skipped, "
              f"{pickup_stats['duplicates_merged']} duplicate(s) "
              f"merged, {pickup_stats['already_picked_up']} already "
              f"picked up same-day)")
        for err in pickup_stats["errors"]:
            print(f"  pickup warning: {err}")
    for rec, reason in excluded:
        print(f"EXCLUDED {rec['invoice']} {rec['order_name']}: {reason}")
    for r in deliveries + pickups:
        if r.get("review"):
            print(f"REVIEW {r['customer']} #{r['order']}: {r['review']}")
    for r in pickups:
        if r.get("record", {}).get("staff"):
            print(f"STAFF {r['customer']} #{r['order']}: "
                  f"{r['record']['staff']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
