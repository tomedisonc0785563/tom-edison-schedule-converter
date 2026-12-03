"""Write driver schedules into Tom's Google Sheet (and read previous
days' tabs back for equipment pickups).

One spreadsheet, one tab per day: the tab is named like
"1118 Wednesday" (MMDD Weekday), with the same layout as the Excel
schedule — blue band + "Rules and Conditions" on row 1, header row
14, data from row 16, red pickup rows, yellow Notes cells, #fbbc04
Ready cells, Arial 10 with bold times, Contact merged across J:K,
frozen at row 15, filter on the table.

Every Submit creates a NEW tab — an existing tab is never
overwritten, because the finished tabs hold the drivers, vehicles
and errands Tom's team adds by hand. If a tab with the day's name
already exists, the new one is called "1119 Thursday (2)", then
"(3)", and so on.

How the app talks to Google (it runs on Tom's PC, not on the web):
  * pip install -r requirements.txt  (gspread + google-auth-oauthlib)
  * Put credentials.json in the app's data folder — see
    GOOGLE_SHEETS_SETUP.md for the one-time setup in the Google
    Cloud Console.
  * The first Submit opens the browser once: Tom signs in with the
    Google account that owns the sheet and allows access. The
    permission is saved in token.json in the same data folder, so it
    only asks once. The sheet never needs to be shared with anyone
    else for this to work — the app signs in as Tom.

Where those files live (v1.4, Microsoft Store ready): the Store
install folder is read-only, and a Store user cannot put files next
to the .exe at all, so credentials.json, token.json and
sheet_config.json live in a per-user data folder instead —
%LOCALAPPDATA%\\Tom Edison Schedule Converter on Windows
(~/.local/share/Tom Edison Schedule Converter elsewhere). Files
left next to the old .exe are copied over once, automatically, so
an existing sign-in keeps working.
"""

import json
import os
import shutil
import sys
from datetime import time as _time
from pathlib import Path

import convert  # noqa: E402  (same folder)
import invoices_to_schedule  # noqa: E402  (same folder)

# The workbook to write into. Deliberately empty here: put your own
# spreadsheet ID in sheet_config.json in the app-data folder (see
# GOOGLE_SHEETS_SETUP.md) — never hardcode a real workbook ID in a
# copy you share, or anyone with the code could find your sheet.
SPREADSHEET_ID = ""


def sheet_url():
    """Link to the configured workbook (built from the ID, so it is
    never stale)."""
    return ("https://docs.google.com/spreadsheets/d/"
            + spreadsheet_id() + "/edit")


SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# Sheets colours are 0-1 floats: grey header, blue band, light
# yellow Notes, #fbbc04 Ready (same fills as the Excel writer).
_GREY = {"red": 0.6, "green": 0.6, "blue": 0.6}
_BLUE = {"red": 0.357, "green": 0.584, "blue": 0.976}
_YELLOW = {"red": 1.0, "green": 0.949, "blue": 0.8}
_AMBER = {"red": 0.984, "green": 0.737, "blue": 0.016}
_RED = {"red": 1.0, "green": 0.0, "blue": 0.0}
_WHITE = {"red": 1.0, "green": 1.0, "blue": 1.0}
_BLACK = {"red": 0.0, "green": 0.0, "blue": 0.0}

# Excel column widths are in characters; Sheets wants pixels.
_COL_WIDTHS = invoices_to_schedule.COL_WIDTHS


_APP_DATA_FOLDER = "Tom Edison Schedule Converter"


def _app_dir():
    """Folder the app runs from: next to the .exe when frozen by
    PyInstaller, else next to this file. Used only as the old
    location to migrate files from (see _data_file) — nothing is
    written here anymore, because the Store install folder is
    read-only."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _app_data_dir():
    """Per-user folder for credentials.json, token.json and
    sheet_config.json. On Windows this is
    %LOCALAPPDATA%\\Tom Edison Schedule Converter; elsewhere it is
    ~/.local/share/Tom Edison Schedule Converter. Created on first
    use. This is the writable home for the app's own files now that
    the install folder is read-only (Microsoft Store / MSIX)."""
    if os.name == "nt":
        base = Path(os.environ.get("LOCALAPPDATA", ""))
        if not base:
            base = Path.home() / "AppData" / "Local"
    else:
        base = (Path(os.environ.get("XDG_DATA_HOME", "")) or
                (Path.home() / ".local" / "share"))
    folder = base / _APP_DATA_FOLDER
    folder.mkdir(parents=True, exist_ok=True)
    return folder


def _data_file(name):
    """Path of one of the app's own files (credentials.json,
    token.json, sheet_config.json) in the app-data folder. One-time
    migration: if the file is not there yet but sits next to the old
    .exe (or next to app.py when running from source), it is copied
    over, so an existing Google sign-in keeps working after the
    move. The old copy is left alone."""
    new = _app_data_dir() / name
    if not new.exists():
        old = _app_dir() / name
        if old.exists():
            try:
                shutil.copy2(old, new)
            except OSError:
                pass
    return new


def spreadsheet_id():
    """The workbook to write into. A sheet_config.json in the
    app-data folder ({"spreadsheet_id": "..."}) sets it, so the
    sheet can change without editing the code. SPREADSHEET_ID above
    is a fallback for a private copy only — it is empty in the
    public repo, so a missing config is an error, not a silent
    write into someone else's workbook."""
    cfg = _data_file("sheet_config.json")
    try:
        with open(cfg, encoding="utf-8") as fh:
            data = json.load(fh)
        if data.get("spreadsheet_id"):
            return data["spreadsheet_id"]
    except (OSError, ValueError):
        pass
    if SPREADSHEET_ID:
        return SPREADSHEET_ID
    raise RuntimeError(
        "No Google Sheet configured: put your spreadsheet ID in "
        "sheet_config.json in the app-data folder "
        f"({ _data_file('sheet_config.json').parent}) — see "
        "GOOGLE_SHEETS_SETUP.md.")


def get_client():
    """Sign in to Google Sheets as Tom (first run opens the browser
    once; the permission is then saved in token.json)."""
    try:
        import gspread
    except ImportError:
        raise RuntimeError(
            "The Google Sheets packages are not installed. Run:\n"
            "    pip install -r requirements.txt\n"
            "then click Submit again.")
    creds_file = _data_file("credentials.json")
    if not creds_file.exists():
        raise RuntimeError(
            "credentials.json is missing from the app-data folder:\n"
            f"    {creds_file.parent}\n"
            "Follow GOOGLE_SHEETS_SETUP.md once (it takes a few "
            "minutes), then click Submit again.")
    token_file = _data_file("token.json")
    return gspread.oauth(
        credentials_filename=str(creds_file),
        authorized_user_filename=str(token_file),
        scopes=SCOPES)


def resolve_tab_title(spreadsheet, base_title):
    """A new tab every time, never an overwrite: if the day's tab
    already exists, use "1119 Thursday (2)", then "(3)", and so on.
    Returns (title, was_suffixed)."""
    existing = {ws.title for ws in spreadsheet.worksheets()}
    if base_title not in existing:
        return base_title, False
    n = 2
    while f"{base_title} ({n})" in existing:
        n += 1
    return f"{base_title} ({n})", True


def _fmt_time(value):
    """A time for the sheet: datetime.time -> "5:00 AM", "N/A" and
    anything else passes through as text, blank stays blank."""
    if value is None:
        return ""
    if isinstance(value, _time):
        return value.strftime("%I:%M %p").lstrip("0")
    return value


def _unify_invoice_rows(deliveries, pickups, extra_pickups=None):
    """Invoices-schedule rows (lowercase keys) -> one list of
    driver-schedule dicts, in the order they appear on the tab."""
    rows = []
    for r in list(deliveries) + list(pickups) + list(extra_pickups or []):
        rows.append({
            "driver": r.get("driver") or "",
            "sales": r.get("sales") or "",
            "ready": r.get("ready"),
            "ship": r.get("ship"),
            "arrival": r.get("arrival"),
            "customer": r.get("customer") or "",
            "address": r.get("address") or "",
            "floor_room": r.get("floor_room") or "",
            "contact": r.get("contact") or "",
            "guest": r.get("guest") if r.get("guest") is not None else "",
            "order": r.get("order") if r.get("order") is not None else "",
            "notes": r.get("notes") or "",
            "review": r.get("review") or "",
            "pickup": bool(r.get("pickup")),
        })
    return rows


def _unify_cover_rows(driver_rows, red_rows):
    """Cover-converter driver rows (DRIVER_COLUMNS keys) -> the same
    one-list shape. red_rows holds the 0-based indexes of the
    equipment-pickup lines."""
    rows = []
    for i, r in enumerate(driver_rows):
        rows.append({
            "driver": r.get("Driver") or "",
            "sales": r.get("GC Sales Contact") or "",
            "ready": r.get("Ready") or "",
            "ship": r.get("Ship") or "",
            "arrival": r.get("Arrival") or "",
            "customer": r.get("Customer") or "",
            "address": r.get("Address") or "",
            "floor_room": r.get("Floor, Room") or "",
            "contact": r.get("Contact") or "",
            "guest": r.get("Guest Count")
                     if r.get("Guest Count") is not None else "",
            "order": r.get("Order #") if r.get("Order #") is not None
                     else "",
            "notes": r.get("Notes") or "",
            "review": r.get("Check") or "",
            "pickup": i in set(red_rows or ()),
        })
    return rows


def _schedule_values(rows):
    """The whole tab as a values grid (rows 1..last+1, columns A-P),
    mirroring invoices_to_schedule.write_schedule exactly: blue band
    row 1, header row 14, blank row 15, data from row 16, one blank
    merged row at the end."""
    grid = [[""] * 16]
    grid[0][14] = "Rules and Conditions"
    for _ in range(12):
        grid.append([""] * 16)
    grid.append([c if c is not None else ""
                 for c in invoices_to_schedule.HEADERS])
    grid.append([""] * 16)
    for r in rows:
        grid.append([
            r["driver"], r["sales"], "",
            _fmt_time(r["ready"]), _fmt_time(r["ship"]),
            _fmt_time(r["arrival"]),
            r["customer"], r["address"], r["floor_room"], r["contact"],
            "", r["guest"], r["order"], r["notes"], r["review"], "",
        ])
    grid.append([""] * 16)
    return grid


def _text_format(bold=False, color=None):
    fmt = {"fontFamily": "Arial", "fontSize": 10}
    if bold:
        fmt["bold"] = True
    if color is not None:
        fmt["foregroundColor"] = color
    return fmt


def _range(sheet_id, r1, r2, c1=0, c2=16):
    """A Sheets API grid range, 0-based, end-exclusive."""
    return {"sheetId": sheet_id, "startRowIndex": r1, "endRowIndex": r2,
            "startColumnIndex": c1, "endColumnIndex": c2}


def _repeat(sheet_id, r1, r2, c1, c2, user_format, number_format=None):
    cell = {"userEnteredFormat": dict(user_format)}
    if number_format is not None:
        cell["userEnteredFormat"]["numberFormat"] = number_format
    return {"repeatCell": {
        "range": _range(sheet_id, r1, r2, c1, c2),
        "cell": cell,
        "fields": "userEnteredFormat"}}


def _merge(sheet_id, r1, r2, c1, c2):
    return {"mergeCells": {"range": _range(sheet_id, r1, r2, c1, c2),
                           "mergeType": "MERGE_ALL"}}


def _format_requests(sheet_id, rows):
    """All the styling for the new tab, as one batchUpdate request
    list: column widths, merges, header + band, fonts, the yellow
    Notes cells, the #fbbc04 Ready cells, freeze and filter."""
    last = 15 + len(rows)  # last data row, 1-based (data starts row 16)
    requests = []
    for letter, chars in _COL_WIDTHS.items():
        idx = ord(letter) - ord("A")
        requests.append({"updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "COLUMNS",
                      "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": int(chars * 7 + 5)},
            "fields": "pixelSize"}})
    # Merges: band row 1, header Contact, blank row 15, blank row
    # after the data, and Contact J:K on every data row.
    requests.append(_merge(sheet_id, 0, 1, 0, 14))
    requests.append(_merge(sheet_id, 0, 1, 14, 16))
    requests.append(_merge(sheet_id, 13, 14, 9, 11))
    requests.append(_merge(sheet_id, 14, 15, 0, 14))
    requests.append(_merge(sheet_id, last, last + 1, 0, 14))
    for i in range(len(rows)):
        requests.append(_merge(sheet_id, 15 + i, 16 + i, 9, 11))
    # Blue band + white text, row 1 (O1 gets the blue too, so its
    # white "Rules and Conditions" can be read).
    requests.append(_repeat(sheet_id, 0, 1, 0, 16, {
        "backgroundColor": _BLUE,
        "textFormat": _text_format(color=_WHITE)}))
    # Header row 14: grey, bold; the Address and Floor/Room
    # headers are red, as in Tom's file.
    requests.append(_repeat(sheet_id, 13, 14, 0, 16, {
        "backgroundColor": _GREY,
        "textFormat": _text_format(bold=True)}))
    requests.append(_repeat(sheet_id, 13, 14, 7, 9, {
        "backgroundColor": _GREY,
        "textFormat": _text_format(bold=True, color=_RED)}))
    # Body: Arial 10 everywhere; time columns bold with the
    # h:mm am/pm number format.
    requests.append(_repeat(sheet_id, 15, last, 0, 16, {
        "textFormat": _text_format()}))
    requests.append(_repeat(sheet_id, 15, last, 3, 6, {
        "textFormat": _text_format(bold=True)},
        number_format={"type": "TIME", "pattern": "h:mm am/pm"}))
    # Pickup rows: the whole row red (times bold red).
    for i, r in enumerate(rows):
        if not r["pickup"]:
            continue
        row0 = 15 + i  # 0-based row index of this data row
        requests.append(_repeat(sheet_id, row0, row0 + 1, 0, 16, {
            "textFormat": _text_format(color=_RED)}))
        requests.append(_repeat(sheet_id, row0, row0 + 1, 3, 6, {
            "textFormat": _text_format(bold=True, color=_RED)}))
    # Notes worth a glance: "Same day Pickup" or "Order Set Up".
    # Ready cells with a time in them: #fbbc04.
    for i, r in enumerate(rows):
        row0 = 15 + i
        if r["notes"] == "Same day Pickup" or \
                str(r["notes"]).startswith("Order Set Up"):
            requests.append(_repeat(sheet_id, row0, row0 + 1, 13, 14, {
                "backgroundColor": _YELLOW,
                "textFormat": _text_format(
                    color=_RED if r["pickup"] else _BLACK)}))
        if isinstance(r["ready"], _time):
            requests.append(_repeat(sheet_id, row0, row0 + 1, 3, 4, {
                "backgroundColor": _AMBER,
                "textFormat": _text_format(
                    bold=True,
                    color=_RED if r["pickup"] else _BLACK)}))
    # Filter on the table, starting on the blank row 15 as in the
    # Excel file (A15:P<last>).
    requests.append({"setBasicFilter": {"filter": {
        "range": _range(sheet_id, 14, last, 0, 16)}}})
    return requests


def build_tab_payload(base_title, rows):
    """The new tab's values grid + format requests, without talking
    to Google — used by the writer, and by the dry-run test.
    sheet_id is 0 here; the writer fills in the real one."""
    values = _schedule_values(rows)
    requests = _format_requests(0, rows)
    return {"title": base_title, "values": values,
            "requests": requests, "last_row": 15 + len(rows)}

def _write_tab(spreadsheet, base_title, rows):
    """Create the new tab, fill it, style it, read it back to check.
    Returns {"title", "suffixed", "url"}."""
    title, suffixed = resolve_tab_title(spreadsheet, base_title)
    payload = build_tab_payload(title, rows)
    values = payload["values"]
    last = payload["last_row"]
    resp = spreadsheet.batch_update({"requests": [{
        "addSheet": {"properties": {
            "title": title,
            "gridProperties": {"rowCount": max(100, last + 10),
                               "columnCount": 16,
                               "frozenRowCount": 14}}}}]})
    sheet_id = resp["replies"][0]["addSheet"]["properties"]["sheetId"]
    spreadsheet.values_update(
        f"'{title}'!A1:P{last + 1}",
        params={"valueInputOption": "USER_ENTERED"},
        body={"values": values})
    requests = payload["requests"]
    for req in requests:
        rng = (req.get("repeatCell") or req.get("mergeCells")
               or req.get("updateDimensionProperties")
               or req.get("setBasicFilter", {}).get("filter", {}))
        if isinstance(rng, dict) and "range" in rng:
            rng["range"]["sheetId"] = sheet_id
    spreadsheet.batch_update({"requests": requests})
    # Read it back: the header row and the data row count must
    # match what was sent, or the tab is not ready to use. (The
    # API trims trailing empty cells, so the header is padded
    # before comparing; blank rows inside the range may come back
    # as empty lists, so only non-empty data rows are counted.)
    ws = spreadsheet.worksheet(title)
    back = ws.get(f"A14:P{last}")
    headers = [str(c).strip() for c in (back[0] if back else [])]
    headers += [""] * (16 - len(headers))
    want = [str(c or "").strip() for c in
            invoices_to_schedule.HEADERS]
    data_rows = [r for r in back[1:] if any(str(c).strip() for c in r)]
    if headers != want or len(data_rows) != len(rows):
        raise RuntimeError(
            f"Wrote the '{title}' tab but the read-back does not match "
            f"({len(data_rows)} data rows, header {headers!r}) — check "
            f"the sheet before using it.")
    return {"title": title, "suffixed": suffixed,
            "url": sheet_url() + f"#gid={sheet_id}"}


def write_schedule_to_sheet(day, deliveries, pickups, extra_pickups=None,
                            client=None, dry_run=False):
    """Invoices page source -> a new tab in the Google Sheet.
    day is a datetime.date; the tab is named "MMDD Weekday".
    With dry_run=True nothing is sent — the payload is returned for
    testing instead."""
    rows = _unify_invoice_rows(deliveries, pickups, extra_pickups)
    base_title = invoices_to_schedule.sheet_name_for(day)
    if dry_run:
        payload = build_tab_payload(base_title, rows)
        payload["suffixed"] = False
        return payload
    client = client or get_client()
    spreadsheet = client.open_by_key(spreadsheet_id())
    return _write_tab(spreadsheet, base_title, rows)


def write_cover_schedule_to_sheet(sheet_date, driver_rows, red_rows=None,
                                  fallback_stem="", client=None,
                                  dry_run=False):
    """Cover-sheet driver schedule -> a new tab. sheet_date is the
    date printed on the cover page ("" when unreadable — then the
    input file's name is the tab title instead)."""
    rows = _unify_cover_rows(driver_rows, red_rows)
    parsed = convert._parse_sheet_date(sheet_date)
    if parsed is not None:
        base_title = (f"{parsed.month:02d}{parsed.day:02d} "
                      f"{parsed.strftime('%A')}")
    else:
        base_title = (fallback_stem or "Cover schedule")[:100]
    if dry_run:
        payload = build_tab_payload(base_title, rows)
        payload["suffixed"] = False
        return payload
    client = client or get_client()
    spreadsheet = client.open_by_key(spreadsheet_id())
    return _write_tab(spreadsheet, base_title, rows)


def list_tabs(client=None):
    """Tab titles in the workbook, most recent (by MMDD) first."""
    client = client or get_client()
    spreadsheet = client.open_by_key(spreadsheet_id())
    titles = [ws.title for ws in spreadsheet.worksheets()]

    def _key(title):
        import re
        m = re.match(r"(\d{2})(\d{2}) ", title)
        return (int(m.group(1)), int(m.group(2))) if m else (0, 0)

    return sorted(titles, key=_key, reverse=True)


# --------------------------------------------------------------------------
# Reading a tab back: previous days' equipment pickups
# --------------------------------------------------------------------------

def _is_red_color(color):
    """A Sheets foregroundColor dict: red is (1, 0, 0)."""
    if not isinstance(color, dict):
        return False
    return (color.get("red", 0) > 0.9 and color.get("green", 0) < 0.15
            and color.get("blue", 0) < 0.15)


def _cell_is_red(cell):
    try:
        return _is_red_color(cell["effectiveFormat"]["textFormat"]
                             ["foregroundColor"])
    except (KeyError, TypeError):
        return False


def _grid_to_row_pairs(grid):
    """A tab's rowData (values + formats, as the Sheets API returns
    them) -> [(row_dict, is_red)] in convert's shape. The header row
    is found wherever it sits (Tom's tabs have the roster above it),
    and header names are matched loosely, the same as the Excel
    reader. Raises ValueError when no Customer column is found."""
    header = None
    col = {}
    for r, row in enumerate(grid[:25]):
        mapping = {}
        for i, cell in enumerate(row.get("values", [])):
            value = cell.get("formattedValue")
            if isinstance(value, str):
                name = convert._HEADER_ALIASES.get(value.strip().lower())
                if name and name not in mapping:
                    mapping[name] = i
        if "Customer" in mapping:
            header = r
            col = mapping
            break
    if header is None:
        raise ValueError("no Customer column found")
    pairs = []
    for row in grid[header + 1:]:
        cells = row.get("values", [])
        row_dict = {}
        for name, i in col.items():
            cell = cells[i] if i < len(cells) else {}
            row_dict[name] = cell.get("formattedValue")
        if row_dict.get("Customer") in (None, ""):
            continue  # blank row, not an order
        valued = [c for c in cells if c.get("formattedValue") not in
                  (None, "")]
        is_red = bool(valued) and all(_cell_is_red(c) for c in valued)
        pairs.append((row_dict, is_red))
    return pairs


def read_tab_grid(client, title):
    """A tab's values + text colours, via the Sheets API (gspread
    alone only returns values, and the red rows are what mark a
    pickup). Returns the rowData list."""
    from google.auth.transport.requests import AuthorizedSession

    url = ("https://sheets.googleapis.com/v4/spreadsheets/"
           + spreadsheet_id())
    params = {
        "ranges": [f"'{title}'!A1:P500"],
        "fields": ("sheets(data(rowData(values(formattedValue,"
                  "effectiveFormat(textFormat(foregroundColor))))))"),
    }
    session = AuthorizedSession(client.auth)
    resp = session.get(url, params=params)
    resp.raise_for_status()
    data = resp.json()
    sheets = data.get("sheets", [])
    if not sheets:
        raise ValueError(f"tab '{title}' not found")
    return sheets[0].get("data", [{}])[0].get("rowData", [])


def pickups_from_sheet_tabs(client, titles):
    """Equipment-pickup lines from previous days' tabs in the Google
    Sheet — the same rules as the Excel reader (convert.py): black
    rows become red pickup lines, red rows are skipped, an order
    already picked up that same day is not picked up again, and the
    same customer + address + floor/room is added only once.
    Returns (pickup_rows, stats); the tabs are only read, never
    changed."""
    stats = {"files": 0, "rows_seen": 0, "red_skipped": 0,
             "duplicates_merged": 0, "already_picked_up": 0,
             "pickups": 0, "errors": []}
    seen = set()
    pickups = []
    for title in titles:
        try:
            grid = read_tab_grid(client, title)
            pairs = _grid_to_row_pairs(grid)
        except Exception as exc:  # noqa: BLE001 - report, keep going
            stats["errors"].append(f"{title}: {exc}")
            continue
        stats["files"] += 1
        pickups.extend(convert._pickups_from_row_pairs(pairs, stats, seen))
    stats["pickups"] = len(pickups)
    return pickups, stats


def previous_day_pickups_from_tabs(client, titles, existing_pickups=None):
    """Previous days' tabs -> invoices-schedule pickup rows,
    de-duplicated against the same-day pickups already made from
    the invoices. Returns (pickup_rows, stats)."""
    rows, stats = pickups_from_sheet_tabs(client, titles)
    return invoices_to_schedule.previous_day_pickups_from_rows(
        rows, stats, existing_pickups)
