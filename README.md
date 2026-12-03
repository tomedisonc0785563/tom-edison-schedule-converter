# Tom Edison Schedule Converter

Turns a Catertrax catering day into a driver's schedule — from a
**"Cover Sheets" PDF** (one day per page, one boxed row per order) or
from a saved **"print all invoices" page source** (`.html`). The output
is an Excel sheet in driver-schedule format, or — optionally — a new tab
in a Google Sheet, one tab per day.

Runs entirely on your own computer. The Excel path needs no internet,
no uploads, no account and no API. Free and open source (MIT).

**What it does**

- Reads image-only cover-sheet PDFs with offline OCR (Tesseract), or
  text PDFs directly when the PDF carries real text.
- Builds the driver schedule: Ready / Ship / Arrival, customer,
  address, floor & room, event contact **with phone number** (from the
  invoices source), guest count, order number and notes.
- Applies the daily rules: "Order Set Up" and "Staff on site" notes,
  same-day pickups as separate red entries, and equipment-pickup lines
  from previous days' schedules (red rows skipped, duplicates merged,
  an order already picked up that same day not picked up again).
- Flags anything worth a human look in a `Check` / `REVIEW` column
  instead of guessing.
- Window app (`app.py`) for both inputs, or plain command line.
- Optional Google Sheets output: each day becomes a new tab, never
  overwriting a finished tab.
- Packs into a desktop program with PyInstaller (`build.bat`), and is
  set up for the Microsoft Store as an MSIX package (`packaging/`).

## What you need

### 1. A computer (Windows or Mac)
Any normal laptop. Nothing is installed on a server.

### 2. Python 3.11 or newer
- Windows: download from [python.org](https://www.python.org/downloads/),
  and **tick "Add python.exe to PATH"** during install.
- Mac: `brew install python`
- Check it worked: open a terminal and run `python --version`
  (Mac: `python3 --version`).

### 3. VS Code (the editor)
Download from [code.visualstudio.com](https://code.visualstudio.com/).
This is just where you open the project folder and run the script from its
built-in terminal (`Ctrl+`` ` on Windows, `Cmd+`` ` on Mac).
Install the free **Python extension** inside VS Code when it suggests it.

### 4. Tesseract OCR (the reader) — this is the important one
Your cover-sheet PDFs are **image PDFs**: the page is a picture, with no
text inside for a normal PDF tool to find. Tesseract is the free,
offline program that reads the printed words out of the picture.
- Windows: download the installer from
  https://github.com/UB-Mannheim/tesseract/wiki — run it, and tick
  "Add to PATH" if offered. If it isn't on the PATH, open `convert.py`
  and set `TESSERACT_CMD` to the full path, e.g.
  `r"C:\Program Files\Tesseract-OCR\tesseract.exe"`.
- Mac: `brew install tesseract`
- Check it worked: `tesseract --version` in a terminal.

### 5. The Python libraries (one command, needs internet once)
In VS Code, open this folder, open the terminal, and run:

Windows:
```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

Mac:
```
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

What each library is for:
| Library | Job |
|---|---|
| PyMuPDF (`pymupdf`) | Renders each PDF page to a picture for OCR, and reads real text if a PDF ever has any |
| pytesseract | Talks to Tesseract OCR |
| pdf2image / Pillow | Image handling |
| pandas | Data handling (used by OCR output) |
| openpyxl | Writes the `.xlsx` file with formatting |

After this one-time install, **everything runs offline**.

### 6. Your files
- The cover-sheet PDF(s) from Catertrax.
- Nothing else. The script already knows the layout: one boxed row per
  order, columns in the fixed order shown below.

## How to run it

```
python convert.py cover_page.pdf
python convert.py cover_page.pdf -o Friday_Oct_2.xlsx
python convert.py folder_of_pdfs/ -o week.xlsx
```

It prints how many orders it found per file, and writes the Excel file
next to it.

## Window app — no terminal needed

If you'd rather not type commands, use `app.py` — the same converter
with a window on it:

1. Open this folder in VS Code, open the terminal, and run:
   ```
   python app.py
   ```
   (On Windows you can also just double-click `app.py`. To run it with
   no black window flashing up at all, use `pythonw app.py` instead.)
2. Click **Choose cover sheet PDF…** and pick the cover-sheet PDF.
3. Pick the layout — **Driver schedule** (the usual one) or **Cover
   sheet layout** — and click **Convert**.
4. The Excel file is saved next to the PDF (same name, `.xlsx`) and
   **pops open in Excel by itself**. If it doesn't, click **Open the
   Excel sheet** in the window.

The window tells you how many orders it found, and lists any rows
flagged REVIEW so you can check them against the PDF. It needs the
same setup as above (Python libraries + Tesseract) — nothing extra.

### Equipment pickups from previous days

If yesterday's equipment still needs collecting, the app can add the
pickup lines to the new schedule for you:

1. Before converting, click **Add previous schedule(s)…** and pick
   the previous days' driver-schedule `.xlsx` files (you can pick
   more than one).
2. Convert as usual. For every row in those files that is **not**
   already red, the app adds one red pickup line at the bottom of the
   new schedule: Guest Count says "Pick up", the Order # is removed,
   Notes says "Equipment Pickup", and Ready / Ship / Arrival stay
   blank to fill in. Driver and GC Sales Contact carry over from the
   old row; Vehicle is left blank, to assign fresh.
3. Rows already coloured red are skipped — they were already picked
   up. And if several old orders went to the same customer, same
   address and same floor & room, you get just one pickup line.

The old schedule files are only read, never changed. Pickup lines
are added to the driver schedule only, not the cover layout. From the
terminal, the same thing is `python convert.py new.pdf --pickup
old.xlsx -o tomorrow.xlsx` (repeat `--pickup` for more files).

The pickup reader accepts hand-made schedule files too, not
just files the converter produced: it finds the header row wherever it
sits (for example row 14, under a driver roster)
and matches header names loosely ("Floor . Room" counts as
"Floor, Room", trailing spaces are ignored). If a file has no
Customer column at all, the app says so in the Details box instead of
adding nothing silently.

## Make it a desktop app you can give to someone

If someone else needs the converter but doesn't have Python or
Tesseract, you can pack the whole thing into a **program folder**
they just open and run — no install, nothing else needed on their
computer. This uses PyInstaller, a free packager.

1. On **your Windows PC**, in this folder, double-click `build.bat`
   (or run `build.bat` in VS Code's terminal). The first build takes a
   few minutes.
2. It makes a folder, `dist\Tom Edison Schedule Converter\`, with
   `Tom Edison Schedule Converter.exe` inside it — about 150 MB,
   because Python, the libraries and Tesseract are all packed inside it.
3. Send that whole folder to the other person (USB stick, Google Drive,
   email — zip it first if you send it). They open the folder and
   double-click the `.exe` and the window opens.
   That's it: no Python, no Tesseract, no setup on their side.

Two things to know:
- A Windows program can only be built on Windows, so this step runs on
  your PC — it can't be built on a Mac or on the web.
- The first time they run it, Windows may show "Windows protected
  your PC" because the file is new and unsigned. They click **More
  info**, then **Run anyway**. That's normal for a home-made app.
  (It goes away entirely once the app is in the Microsoft Store —
  see "Microsoft Store (MSIX) ready" below.)
- If you change the converter later, just run `build.bat` again and
  send the new folder.
- **If Windows blocks `build.bat` itself** ("Smart App Control blocked
  a file that may be unsafe"): that's because the file was downloaded
  from the internet, so Windows marks it untrusted. Right-click
  `build.bat` → **Properties** → tick **Unblock** at the bottom →
  OK, then double-click it again. (Or in PowerShell in that folder:
  `Unblock-File build.bat`.) The same thing can happen to the other
  person when they download the program — they unblock it the same way,
  or hand it over on a USB stick instead, which skips the download mark
  entirely.

(Mac/Linux: `bash build.sh` does the same thing and makes a
`dist/Tom Edison Schedule Converter/` folder.)

## The Excel columns — the driver schedule (default)

```
Driver | GC Sales Contact | Vehicle | Ready | Ship | Arrival |
Customer | Address | Floor, Room | Contact (merged J:K) | Guest Count |
Order # | Notes | Check
```

Column K is blank on purpose — the Contact column is merged across
J:K so long contact details (name + phone number) fit, and
Guest Count / Order # / Notes / Check sit one column further right
than they used to. This matches the driver-schedule format used here,
which also leaves column K blank after Contact.

Each column comes from the cover sheet like this:

| Schedule column | Comes from |
|---|---|
| Driver | **Blank** — not on the cover sheet, fill in by hand |
| GC Sales Contact | Sales Person name as printed |
| Vehicle | **Blank** — not on the cover sheet, fill in by hand |
| Ready / Ship / Arrival | Food Ready / Ship Time / Arrival Time |
| Customer | The name from "Day Number" — the word after the day code: "FRI #4 STRIPE AM" gives STRIPE, "FRI #1A UBER SALAD" gives UBER, "FRI # SNAPCHAT AM" gives SNAPCHAT. Falls back to "Shipped By" (shortened) or the Event Contact when a row has no Day Number. |
| Address | Street address as printed |
| Floor, Room | Floor and Room # joined together |
| Contact | Event Contact name — phone numbers are **not** on the cover sheet, add them by hand |
| Guest Count | Guest Count |
| Order # | The day-number code: "FRI #1A UBER SALAD" becomes "1A", "FRI #4 STRIPE AM" becomes "4". Falls back to the 7-digit order number when there is no Day Number. |
| Notes | Event Name when there is one ("Lunch", "Club Med"), otherwise blank |
| Check | REVIEW flags — see below |

To get the old layout instead — one column per cover-sheet field
(Date, Order No, Event Contact, Shipped By, Food Ready, Ship Time,
Arrival Time, Guest Count, Address, City, Postal Code, Floor, Room #,
Event Name, Day Number, Sales Person, Check) — run:
```
python convert.py cover_page.pdf --format cover
```
Or change `OUTPUT_FORMAT` at the top of `convert.py` to `"cover"`.

## Tested on the real sheet (Nov 8, 2026)

The converter was run end to end on the Friday, October 2, 2026 cover
sheet with Tesseract 5.3.4: **all 12 orders found, 192 of 192 cells
exactly right** against the hand-checked corrected file. The fixes that
got it there, all in `convert.py`:
- A lone single-digit Guest Count ("9", order 5023549) that the full-page
  OCR pass drops entirely is recovered by a targeted second pass — the
  row's Guest Count zone is cropped, enlarged and re-read as one line of
  digits only. It only runs on rows with no Guest Count, so it can never
  overwrite a value already found.
- A stray `O` inserted into a postal code ("L1W O0B9" for "L1W 0B9", as
  seen on a Windows run) is dropped only when the result validates as a
  Canadian postal code; anything else stays flagged REVIEW, never guessed.
- "Uber Canada Inc." keeps its trailing period (the zone parser strips
  trailing punctuation, so it is put back for "Inc").

One thing that was tried and rejected: Tesseract PSM 6 found the lone
"9", but it merged lines from neighbouring columns and dropped the
score to 148/192, so the converter keeps the default PSM 3 plus the
targeted second pass above.

The only REVIEW flag left on the Oct 2 sheet is the Innovation Cafe
order (5023615), which has no address printed on the sheet at all — the
converter correctly flags a blank that is blank in the source.

## Tested on the Tuesday, November 10, 2026 sheet (Nov 9, 2026)

22 orders over 2 pages, run in text mode — this PDF was printed from
Edge, so it carries real text and needs no OCR. One fix came out of
it: the times/guest column boundary moved from 0.42 to 0.44, because
a long time like "12:01:30 AM" pushes its AM past 0.42 and the old
boundary silently dropped it. That move then broke the Guest Count
rescue pass on scanned sheets — its crop used the same boundary,
slicing the "G" of "Guest Count:" in half, which Tesseract read as
a "5", turning a Guest Count of 9 into 59. The rescue now crops from
0.42 (`RESCUE_GUESTS_X`) while word grouping keeps 0.44, and the Oct 2
sheet re-verified clean after the fix (Guest Count 9 correct). Two rows flagged REVIEW, both genuinely
blank addresses in the source. Output saved as `Cover_Sheets_Nov10.xlsx`.

## The "Check" column — read this before using the sheet

OCR on a clean print is very good, but it can still mix up look-alike
characters (`1` vs `I`, `0` vs `O`) — most dangerously in addresses and
postal codes. So the script flags a row `REVIEW` when:
- its average OCR confidence is below 85%, or
- Event Contact, Address or Guest Count came out blank.

Those rows are highlighted yellow in Excel. Check them against the PDF
before using the sheet. Everything else can be trusted as printed.

## If Catertrax ever gives you a real text PDF

If there is an export/download option in Catertrax that produces a PDF
with selectable text (instead of Print to PDF), use that file. The script
detects real text and uses it directly — no OCR, near 100% accurate.

## Files in this folder

| File | What it is |
|---|---|
| `convert.py` | The whole converter. All settings are at the top. |
| `app.py` | Window app for the converter: pick a PDF or an invoices `.html`, pick Driver or Cover layout, click Submit and the Excel pops open in Excel by itself. Same converter underneath, no extra setup. Run with `python app.py` (or double-click it on Windows; `pythonw app.py` runs with no console window). The driver schedule is saved as "Driver's Schedule R-A - MMDD Weekday.xlsx" (date + weekday from the cover page; "R-A" not "R/A" because Windows does not allow "/" in a file name). Equipment pickups: pick previous days' schedule files and black rows become red pickup lines at the bottom of the new schedule — Guest Count "Pick up", Order # removed, Notes "Equipment Pickup", Ready/Ship/Arrival blank, Driver/Sales Contact carried over, Vehicle blank; red rows skipped, same customer + address + floor/room merged to one line. Hitting Submit with pickup files but the Cover layout selected asks whether to switch to Driver schedule instead of silently skipping the pickups. |
| `build.bat` | Windows builder (added 2026-11-09): double-click it and it packs the app + Tesseract into a `dist\Tom Edison Schedule Converter\` program folder anyone can run with nothing installed. See "Make it a desktop app" above. |
| `build.sh` | Same builder for Mac/Linux (`bash build.sh`). |
| `requirements.txt` | The Python libraries to install. |
| `README.md` | This file. |
| `sample_output.xlsx` | Example output in the driver-schedule format, built by `make_sample.py` from fictional sample data, so you can see the exact Excel layout before running it yourself. |
| `make_sample.py` | The small script that built the sample from fictional rows (never real order data). |
| `invoices_to_schedule.py` | Invoices page source (.html) -> Driver's Schedule. See "Invoices page source" below and `INVOICES_MAPPING.md`. |
| `sheet_output.py` | Google Sheets output: writes the schedule as a new tab, reads previous days' tabs back for pickups. See `GOOGLE_SHEETS_SETUP.md`. |
| `sheet_config.example.json` | Copy to `sheet_config.json` (in the app-data folder) and put your Google Sheet's ID in it. Never commit the real one. |
| `GOOGLE_SHEETS_SETUP.md` | One-time Google Sheets setup: Cloud Console project, sign-in, where the files go. |
| `INVOICES_MAPPING.md` | Full mapping from invoice fields to schedule columns, with the rules learned from real day sheets. |
| `packaging/` | Microsoft Store (MSIX) files: `AppxManifest.xml`, `PRIVACY_POLICY.md`, icon `Assets/`, and its own `README.md` with the submit steps. |
| `test_sheet_output.py`, `test_app_sheet.py` | Tests for the Sheets output and the window app (see `CONTRIBUTING.md`). |

## Troubleshooting

- **`tesseract is not installed or not in your PATH`** — Tesseract isn't
  installed, or VS Code's terminal was opened before you installed it.
  Close and reopen VS Code, or set `TESSERACT_CMD` in `convert.py`.
- **0 orders found** — the PDF may be a different layout, or the scan is
  too faint. Try a higher DPI: `python convert.py file.pdf --dpi 400`.
- **A column is always blank** — the layout shifted. The column zones are
  the `ZONES` dict at the top of `convert.py`; they are fractions of the
  page width and can be nudged.
- **Weird characters in one row** — check the `Check` column first; that
  row was probably flagged REVIEW already.

## Invoices page source -> Driver's Schedule (new 2026-11-16)

`invoices_to_schedule.py` builds the same Driver's Schedule from a
Catertrax "print all invoices" page source (.html) instead of a
cover-sheet PDF:

    python invoices_to_schedule.py <invoices.html>

It fills every column except Driver and Vehicle, and adds the Event
Contact's phone number ("Name - phone", as printed in the invoice).
Full mapping in `INVOICES_MAPPING.md`. Rules learned from the Nov 17
pair: Notes from the last section (Delivery Charge) — "Setup"/"Set Up"
-> "Order Set Up", otherwise "Equipment Pick Up"; "; Staff on site"
added when a Service Staff listing is booked; same-day pickups become
separate red entries (Guest "Pick up", Notes "Same day Pickup",
Arrival = pickup time from the Delivery Charge text).

## Window app — now does both (v1.2, 2026-11-16)

`app.py` ("Tom Edison Schedule Converter", run with `python app.py`)
now starts with "WHAT ARE YOU CONVERTING?":

- **Cover sheet PDF** — the original converter: pick the PDF, pick
  Driver or Cover layout, Submit. Nothing changed here.
- **Invoices page source** — pick the saved .html from Catertrax
  "print all invoices". The layout choice is switched off, because
  invoices always make a driver schedule. Submit builds the
  schedule from the invoices (phone numbers, same-day pickups,
  "Order Set Up" / "Staff on site" — see `INVOICES_MAPPING.md`).

Either way, the "PREVIOUS DAYS' SCHEDULES" card works the same:
add yesterday's schedule file(s) and their orders become red
equipment-pickup lines at the bottom of the new schedule. With
invoices, the same-day pickups from the page source come first,
then the previous days' lines; an order that is already a same-day
pickup is not added twice. The same option exists on the command
line: `python invoices_to_schedule.py day.html --pickup
yesterday.xlsx` (repeatable).

The same `build.bat` builds the program folder — it still builds `app.py`,
so the one program now does both jobs. No new build steps.

## Google Sheets output (v1.3, 2026-11-17)

Clicking **Submit** now writes the driver schedule as a **new tab**
in your Google Sheet instead of an Excel file — same layout, same
rules, tab named like "1118 Wednesday" (MMDD Weekday). Which sheet:
copy `sheet_config.example.json` to `sheet_config.json` in the
app-data folder (`%LOCALAPPDATA%\Tom Edison Schedule Converter\` on
Windows) and put your spreadsheet's ID in it (the long string in the
sheet's URL). Never put a real sheet ID in the code.

- **A new tab every time.** An existing tab is never overwritten —
  the finished tabs hold the drivers, vehicles and errands added by
  hand. If a tab with the day's name already exists, the new one is
  called "1119 Thursday (2)", then "(3)".
- **Previous days from the Sheet.** The "PREVIOUS DAYS' SCHEDULES"
  card has an "Add previous day(s) from the Google Sheet…" button:
  pick the tab (most recent first) and its orders become the red
  pickup lines, with the same rules as the Excel files — red rows
  skipped, an order already picked up that same day not picked up
  again, no duplicates. Excel files still work too.
- **If Google Sheets fails** (not signed in yet, no internet, …),
  the app saves the Excel file instead and says why — the schedule
  is never lost. The button under the details box opens the new tab
  (or the Excel file, when that is what was saved).
- **Cover layout stays Excel.** The "Cover sheet layout" does not
  match the Sheet's tabs, so it still saves as an `.xlsx` file.
  Only the driver schedule goes to the Sheet.
- **One-time setup on your PC:** `GOOGLE_SHEETS_SETUP.md`
  (install the packages, create the sign-in in the Google Cloud
  Console, put `credentials.json` in the app-data folder
  `%LOCALAPPDATA%\Tom Edison Schedule Converter\`, sign in once).
  Command line: `python invoices_to_schedule.py day.html --sheet`.

## Microsoft Store (MSIX) ready (v1.4, 2026-12-01)

- **Credentials moved.** `credentials.json`, `token.json` and
  `sheet_config.json` now live in the per-user app-data folder
  (`%LOCALAPPDATA%\Tom Edison Schedule Converter\` on Windows),
  not next to the program — the Store install folder is read-only.
  Files left next to an older build are copied over once,
  automatically, so an existing sign-in keeps working.
- **Build is a folder, not one file.** `build.bat` now uses
  `--onedir` and the program is called **Tom Edison Schedule
  Converter** (the old "CoverReportPDF Converter" .exe name is
  gone — the name now matches the window title everywhere).
- **Packaging files** live in `packaging/`: `AppxManifest.xml`
  (fill in the three `REPLACE-WITH-...` values from Partner Center
  after reserving the name), `PRIVACY_POLICY.md` (draft — host it
  and replace the contact-email placeholder), and `README.md`
  (the full step-by-step: icons, packing the MSIX, WACK, submit).
  A draft icon set is already in `packaging/Assets/` (see
  `packaging/make_icons.py`); replace it with your own mark if you
  prefer. Still to do: the Partner Center account + name
  reservation, and the submission itself.

## License

MIT — see `LICENSE`. Free to use, copy, modify and share.

