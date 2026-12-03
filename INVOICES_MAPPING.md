# Invoices page source → Driver's Schedule — mapping learned 2026-11-16

Source pair studied: the Catertrax "print all invoices" page source for
Tuesday 2026-11-17
(`view-source_https___gourmetcuisine.catertrax.com_shopa_print_all_invoices.asp_type_invoices_date_11_17_2026.html`,
28 invoices) and Tom's output file for the same day
(`Drivers_new_schedule_output_format.xlsx`, sheet "1117 Tuesday",
25 delivery rows + 9 pickup rows).

Builder: `invoices_to_schedule.py` (stdlib + openpyxl only).
Run: `python invoices_to_schedule.py <invoices.html> [-o out.xlsx]`
Output name: `Driver's Schedule R-A - MMDD Weekday.xlsx`
(sheet name "MMDD Weekday", header row 14, data from row 16,
Driver and Vehicle left blank).

## Field mapping (delivery rows)

| Schedule column | Source in the invoice |
|---|---|
| GC Sales Contact | Sales Person. Blank in the invoice → temporary stand-in if one is known (STRIPE → Avnaaz, temporary, per Tom 2026-11-16), else blank + REVIEW. |
| Ready / Ship / Arrival | Food Ready / Ship Time / Arrival Time. "N/A" is written in as the text "N/A" (Tom, 2026-11-16). |
| Customer | Day Number when it carries a code, else Order Name — text after the `#code`, trailing meal words / AM / PM trimmed from the END only (SALAD, FRUIT, LUNCH, BREAKFAST, DINNER, BRUNCH, SNACK, COFFEE, G&G, AM, PM). "UBER SALAD" → UBER; "UBER LUNCH party smart day" stays whole. PALO ALTO's Day Number says #18, its Order Name #25 — the Day Number wins. The Day Number is missing the code for SNAPCHAT AM, SNAP SALAD and CUBE, so those fall back to the Order Name. |
| Address | Delivery/Pickup Address (2nd Address). On-Site Delivery has none → "325 Front St W" (Gourmet's address, as for CUBE). |
| Floor, Room | Floor + Room # joined with ", ". Blank in the invoice → known floor for that address if one is known (3015 Convair Dr → floor 2, per Tom 2026-11-16). |
| Contact | "Event Contact - Contact Phone", phone verbatim as printed |
| Guest Count | Guest Count |
| Order # | Code after `#` in the Day Number, else in the Order Name (digits → number, e.g. 18; "1A" stays text) |
| Notes | See below |
| REVIEW (col O) | Genuine flags only (see below) |

Sort: delivery rows by Ready, then Ship, then Arrival, then Order #.
An "N/A" Ready sorts first, as midnight.

## Notes — one value, by priority

Notes is a single value, decided in this order (Tom, 2026-11-16):

1. "Setup" / "Set Up" in the last section (Delivery Charge)
   → **Order Set Up**
2. else the word **Staff** mentioned anywhere in the invoice
   → **Staff on site**
3. else → **Equipment Pick Up**

Order Set Up has higher priority than Staff on site: an order
with both gets "Order Set Up", not both. Any mention of Staff
counts, even with other words around it — the old rule needed a
line reading exactly "Service Staff" and missed the Wed #10 YYZ14
invoice, where it appears as "Service Staff Rates". "Staff Meals"
is food (e.g. "Uber Staff Meals") and does not count.
2026-11-17: only YYZ14 #13 has staff (Bartender x 1, 3:30–7:00 pm)
— and it also has Setup, so its Notes is "Order Set Up".

The Notes cell is filled light yellow when it says **"Same day
Pickup"** or **"Order Set Up"** — Tom, 2026-11-16. "Equipment
Pick Up" is not highlighted.

## Text format

All text is **Arial, size 10**; the time columns (Ready / Ship /
Arrival) are **bold** and the rest is plain — Tom, 2026-11-16. That
matches his file, where the times were the only bold body text.
The header row is bold Arial 10, as before.

Every **Ready** cell that has a time in it is filled **#fbbc04**
(Tom, 2026-11-17). A blank Ready (pickup rows) and "N/A" (not a
time) are not filled. The same fill applies in the cover
converter's driver and cover layouts.

## Same-day pickup — a separate red entry

A pickup entry is made when the Delivery Charge description says
the pickup is today AND a time can be found:

- "Same Day" stated: "Delivery, Setup and Pickup (Same Day)",
  "Same Day Pick Up 2:00 pm", "Pick Up Same Day 2:30 PM",
  "(Same Day at 3pm)", "(12:30pm - Same Day)",
  "Delivery, Set Up and SAME DAY Pickup 6:30 pm".
- OR Pickup mentioned with a time, without "Same Day":
  CUBE "(4-5PM, depending when they are out of the room)" → 4:00 pm
  (start of a range). The spelling "Pick Up" (two words) counts
  the same as "Pickup": ONTARIO #13 on 2026-11-24 says
  "Pick Up - 4:15pm" and was missed until the check matched both
  (fixed 2026-11-23; Nov 17/18/20 counts unchanged).
- "Next Day Pickup" (AFFIRM, "Between 8:30am and 2:30pm") is NOT
  today — it belongs to the next day's schedule.
- A Pickup with no time at all ("Delivery and Pickup",
  "Delivery, Setup and Pickup") gets no entry.

Pickup entry: Guest Count "Pick up", Notes "Same day Pickup",
Ready blank, Ship = Arrival minus 30 minutes (Tom, 2026-11-16:
C.D.Howe's pickup Ship 2:00 pm is its Arrival 2:30 pm minus 30
minutes), Arrival = pickup time, Order # = day code, Customer /
Address / Floor,Room / Contact / GC Sales Contact copied from the
delivery row, whole row red. A pickup-only invoice (SNAP Equip
Pick Up) keeps Ship blank — it has no delivery to ship from.
If no pickup time is stated (COMPASS HO #27, "(Same Day)" only),
Arrival = the Arrival time of the next delivery to the same
address after this order's own Arrival (Tom, 2026-11-16) — #27's
pickup is 10:45, the Arrival of COMPASS HO #24 at the same
1 Prologis Blvd. If there is no later delivery to that address,
Arrival is blank + REVIEW (and Ship stays blank too, since it is
Arrival minus 30).

Pickup-only invoices (Food Ready AND Ship Time both "N/A", e.g.
SNAP Equip Pick Up) are NOT delivery rows: they become one red
pickup entry, Arrival = Arrival Time, Order # blank, Ship blank.

Previous days' schedules: add them in the app (or `--pickup` on
the command line) and their orders become extra red pickup lines
after the same-day pickups — Notes "Equipment Pickup", Guest
"Pick up", Ready/Ship/Arrival blank, Driver and GC Sales Contact
carried over, Vehicle blank, red rows skipped, same customer +
address + floor/room merged to one line. An order that is already
a same-day pickup from the invoices is not added twice.

An order already picked up on that same day is NOT picked up
again the next day (Tom, 2026-11-17): if the previous day's
schedule has a red row whose Notes says "Same day Pickup", that
order's delivery row in the same file is skipped when building
the next day's pickups. The order is matched by Customer +
Order #; when the pickup row has no Order # (Tom's hand-built
files), it is matched by Customer + Address + Floor/Room, with
addresses normalised ("Ave" is "Avenue") and floors compared by
token ("Cube" is in "CUBE BOARDROOM"); when one side has no floor
written down, the match only counts if that customer has just
one delivery in the file. A red "Equipment Pickup" row does not
suppress anything — it belongs to an order from an earlier day.
Verified 2026-11-17: Nov 18 built with the Nov 17 schedule went
from 21 previous-day lines to 14 (8 orders already picked up
same-day: OXFORD #17/#18, COMPASS HO #24/#27, CUBE, YYZ14 #13,
NIKE, C.D.Howe); Tom's hand-built Tue Nov 10 file went from 18
lines to 15 (CUBE, STRIPE floor 10, SNAPCHAT already picked up
same-day; STRIPE with no floor listed still comes up).
(The Driver was being dropped on the invoices path until
2026-11-16 — the schedule wrote every pickup line with a blank
Driver. Fixed that evening: the driver's name from the previous
day's schedule is now kept, as the rule says. Delivery rows keep
Driver blank, to fill in by hand.)

## Excluded

UGG (#2, 2026-11-17): Event Contact "Innovation Cafe" with
Gourmet's own phone 416-461-5890 — an internal on-site order, no
driver needed. CUBE is also On-Site but has a real external contact,
so it IS included.

## REVIEW flags (col O)

Only genuine problems: Sales Person blank in the invoice (and no
temporary stand-in known), delivery address not listed, same-day
pickup time not stated and no later delivery to the same address,
postal code not in Canadian A1A 1A1 format. An "N/A" time is not
a flag — it is written into the schedule as "N/A". Tom's Nov 17 file had
REVIEW notes "postal code looks wrong (LSW 0G2)" and "(M5) 2P1)" —
the invoices actually say L5W 0G2 and M5J 2P1, both valid, so no
flag is raised for them here.

## Diff vs Tom's Nov 17 file — resolved 2026-11-16

Tom answered the diff questions on 2026-11-16 evening. The builder
now reproduces his file except for the items marked "expected" below
(26 deliveries + 9 pickups in the regenerated file, vs 25 + 9 in his):

1. **C.D.Howe delivery added** — Tom: "Yes, I missed to put delivery
   in my sheet." Included.
2. **OXFORD #17 and #18 same-day pickups added** (12:30 pm each) —
   Tom: "Correct." Included.
3. **McCalls and Stripe pickup entries in his file have no source
   in this HTML** — Tom: "don't worry about it, it was extra
   information that told me personally." Not generated, and no rule
   was coded for them.
4. **COMPASS HO #27 pickup time** — the invoice says "(Same Day)"
   with no time. Tom: "if there is no time given but if we are
   going back to same place again for other delivery, we pickup
   previous order at the same time." Rule coded: Arrival = Arrival
   of the next delivery to the same address (#24, 10:45).
5. **STRIPE PM Sales Person blank** — Tom: "its a missing detail
   in the input, STRIPE sales person is temporarily Avnaaz."
   Coded as a temporary stand-in (TEMP_SALES in the script —
   remove it when Stripe's sales person changes back).
6. **UBER LUNCH Notes** — Tom: "My bad, it should say equipment
   pickup." Rule stands ("Equipment Pick Up").
7. **PALO ALTO Ready** — Tom: 'if it is "N/A" put as "N/A".'
   Coded: an "N/A" time is written into the schedule as the text
   "N/A", not left blank.
8. **STRIPE G&G Arrival** — the page source says 10:30, Tom's
   file says 10:15. Tom: "Stripe 10:30 am is a mistake in the
   page sourse." The builder follows the page source, so the
   regenerated Nov 17 file has that one cell corrected by hand
   to 10:15 with a REVIEW note — this is a one-off correction,
   NOT a rule in the script.
9. **YYZ18 Ship** — Tom's file says 10:30, the page source says
   10:45. Tom: "Amazon YYZ18 10:30 is typo, my bad." The builder
   is right (10:45); no change.
10. **AIR CANADA #10 Floor/Room** — the invoice lists none. Tom:
    "I just know for the location 3015 Convair drive its always
    floor 2 if its not mentioned." Coded as a known-location
    default (LOCATION_FLOOR in the script).
11. **COMPASS HO #24 pickup Floor/Room** — Tom: "you are right,
    i had wrong information." The builder is right
    ("4, outside the Highland room"); his file had #27's room.
12. **Day Number is the authority for Order # / Customer**
    (found while applying the answers): PALO ALTO's Day Number
    says #18 while its Order Name says #25 — Tom's file uses 18.
    The builder now takes the code from the Day Number when it
    carries one, and falls back to the Order Name only when the
    Day Number has no code (SNAPCHAT AM, SNAP SALAD, CUBE).

13. **Pickup Ship = Arrival minus 30 minutes** (Tom, 2026-11-16,
    confirming the guess): C.D.Howe's pickup Ship 2:00 pm is its
    Arrival 2:30 pm minus 30. Coded for every delivery-derived
    pickup entry. A pickup-only invoice (SNAP Equip Pick Up) keeps
    Ship blank. Note this now fills Ship on pickups where Tom's
    file left it blank (COMPASS HO #24 → 2:30 pm, CUBE → 3:30 pm,
    YYZ14 #13 → 6:00 pm, and so on) — if he only wants it on
    C.D.Howe, the rule can be narrowed.
Phone numbers and name spelling are copied verbatim from the
invoice, so they can differ from a hand-made sheet in a few places
(phone punctuation — dashes, dots, spaces or parentheses — and a
name's capitalisation), and a pickup contact now includes the phone.
His file's REVIEW notes "postal code looks wrong (LSW 0G2)" and
"(M5) 2P1)" are not reproduced — the
invoices actually say L5W 0G2 and M5J 2P1, both valid.

## Google Sheets output (v1.3, 2026-11-17)

Submit in the window app (and `invoices_to_schedule.py --sheet`) now
writes the schedule as a new tab in your Google Sheet
(`sheet_output.py`; the sheet is set in `sheet_config.json` — see
`GOOGLE_SHEETS_SETUP.md`) instead of an .xlsx
file — same layout, same rules, tab named "MMDD Weekday". One-time
setup on Tom's PC: `GOOGLE_SHEETS_SETUP.md` (packages, Cloud
Console OAuth, `credentials.json` in the app-data folder, sign in
once). From v1.4 the credentials live in
`%LOCALAPPDATA%\Tom Edison Schedule Converter\`, not next to the
app (Store install folder is read-only); old files are migrated
automatically.

- A new tab every time: an existing tab is never overwritten
  ("1119 Thursday (2)", then "(3)"). The finished tabs hold the
  drivers, vehicles and errands added by hand.
- Previous days' schedules can come from Sheet tabs now ("Add
  previous day(s) from the Google Sheet…" in the app) — the tab is
  read back with values + red font, and the same pickup rules apply
  (verified on the real "1118 Wednesday" tab: 41 rows read, 14
  pickup lines, 3 already-picked-up-same-day suppressed, errand
  rows skipped). Excel files still work too.
- If the Sheet write fails, the app saves the Excel file instead
  and says why. The cover layout still saves as Excel (it does not
  match the Sheet's tabs).

## Nov 20, 2026 schedule (built 2026-11-19)

- Input arrived as a Chrome **view-source wrapper** (saved from the
  view-source tab itself, line numbers + escaped source), not the raw
  page source — the builder now unwraps that form first
  (`_ViewSourceLines` in `invoices_to_schedule.py`) and normalises
  whitespace in text nodes, because this file's label reads
  "Order&nbsp; Name:" (non-breaking space), which previously made the
  parser find zero invoices. Raw files still work unchanged
  (regression: Nov 17 = 28 invoices / 26 deliveries / 9 pickups,
  Nov 18 = 27 / 25 / 5, same as before).
- 15 invoices for Friday, November 20, 2026 → **13 deliveries +
  1 pickup-only row (SNAP Equip Pick Up, Arrival 3:00 PM) + 8
  previous-day pickup lines** from `1119_Thursday.xlsx`
  (10 red rows skipped, 2 duplicates merged, 1 already picked up
  same-day: SNAPCHAT #3 was picked up same-day on Nov 19, so it does
  NOT come up again). UGG #2 excluded (internal, Innovation Cafe).
- No "Same Day" mention anywhere in the Nov 20 invoices, so no
  same-day pickups from deliveries; only Staff mention is
  "Uber Staff Meals" (food, does not count), so no "Staff on site"
  rows. Order Set Up rows: YYZ14 #11, YYZ18 #10.
- APPLIED: STRIPE #5 Sales Person blank → temporary Avnaaz;
  AIR CANADA #7 floor 2 (3015 Convair Dr). One REVIEW: Canon #9
  postal code printed "L6Y0C3" (no space) in the invoice itself.
- File: `Driver's Schedule R-A - 1120 Friday.xlsx` (22 data rows).
