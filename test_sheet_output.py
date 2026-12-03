"""Tests for the Google Sheets output (v1.3).

Run from the cover-sheet-converter folder with the project venv:
    ../.venv/bin/python test_sheet_output.py
(or .venv/bin/python test_sheet_output.py from the project root —
the script adds its own folder to sys.path.)

1. Dry-run payload: build the Nov 18 schedule from the invoices
   page source and check the tab values match the delivered Nov 18
   Excel file cell for cell (except the one hand-correction Tom
   asked for), and that the format requests carry the right fills.
   Skips itself when the real Nov 18 files are not present (they
   hold real order data and are not in the repo).
2. Synthetic fixture: the same dry-run path on the fictional
   invoices in tests/fixtures/invoices_sample.html — always runs,
   so a fresh clone still tests the sheet writer end to end.
3. Tab-name rule: never overwrite — an existing title gets (2).
4. Sheet-tab reader: the real "1118 Wednesday" tab (fetched through
   the Muse Google Sheets connector into /tmp) read back as pickup
   lines, with the same-day suppression applied. Skips itself when
   the fetched grid is not present.
"""

import json
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import convert  # noqa: E402
import invoices_to_schedule as inv  # noqa: E402
import sheet_output as so  # noqa: E402

HERE = Path(__file__).resolve().parent
NOV18_HTML = Path.home() / "workspace/user/files/view-source_https___gourmetcuisine.catertrax.com_shopa_print_all_invoices.asp_type_invoices_date_11_18_2026.html"
NOV18_XLSX = HERE / "Driver's Schedule R-A - 1118 Wednesday.xlsx"
TAB_1118_JSON = Path("/tmp/tab_1118_grid.json")
FIXTURE_HTML = HERE / "tests" / "fixtures" / "invoices_sample.html"


def test_dry_run_matches_excel():
    if not NOV18_HTML.exists() or not NOV18_XLSX.exists():
        print("SKIP dry-run test: the real Nov 18 files are not present "
              "(they hold real order data and are not in the repo)")
        return
    day, records = inv.parse_invoices(NOV18_HTML)
    assert day == date(2026, 11, 18), day
    deliveries, pickups, applied, excluded = inv.build_rows(day, records)
    assert len(deliveries) == 25 and len(pickups) == 5, (
        len(deliveries), len(pickups))
    payload = so.write_schedule_to_sheet(day, deliveries, pickups,
                                         dry_run=True)
    assert payload["title"] == "1118 Wednesday", payload["title"]
    values = payload["values"]
    assert len(values) == 15 + 30 + 1, len(values)  # rows 1-15 + 30 + blank

    # Compare against the delivered Excel file, cell for cell.
    import openpyxl
    wb = openpyxl.load_workbook(NOV18_XLSX, data_only=True)
    ws = wb.active
    diffs = []
    for r in range(1, ws.max_row + 1):
        for c in range(1, 17):
            got = values[r - 1][c - 1]
            want = ws.cell(r, c).value
            # Excel stores times as datetime.time; the payload has
            # "5:00 AM" strings. Normalise both to "5:00 AM".
            got_n = so._fmt_time(got) if got != "" else None
            want_n = so._fmt_time(want) if want is not None else None
            if got == "":
                got_n = None
            if got_n != want_n:
                diffs.append((r, c, got_n, want_n))
    # Exact match: the Nov 18 Excel file was built by the same
    # builder (the STRIPE G&G 10:15 hand-correction was a Nov 17
    # thing, not Nov 18).
    assert diffs == [], diffs
    print("dry-run values match the Nov 18 Excel file exactly")

    # Format requests: 25 Ready fills, yellow Notes, red pickup rows.
    reqs = payload["requests"]
    amber = [r for r in reqs if r.get("repeatCell", {}).get("cell", {})
             .get("userEnteredFormat", {}).get("backgroundColor") == so._AMBER]
    assert len(amber) == 25, len(amber)
    yellow = [r for r in reqs if r.get("repeatCell", {}).get("cell", {})
              .get("userEnteredFormat", {}).get("backgroundColor") == so._YELLOW]
    # Same day Pickup (5) + Order Set Up notes in the Nov 18 rows.
    notes = [r["notes"] for r in so._unify_invoice_rows(deliveries, pickups)]
    assert len(yellow) == sum(
        1 for n in notes
        if n == "Same day Pickup" or n.startswith("Order Set Up")), (
        len(yellow), notes)
    merges = [r for r in reqs if "mergeCells" in r]
    assert len(merges) == 5 + 30, len(merges)  # band/header/blanks + 30 rows
    assert any("setBasicFilter" in r for r in reqs)
    print(f"formats OK: {len(amber)} Ready fills, {len(yellow)} yellow "
          f"Notes cells, {len(merges)} merges, filter present")


def test_dry_run_synthetic_fixture():
    """Same dry-run path on fictional invoices — runs everywhere."""
    day, records = inv.parse_invoices(FIXTURE_HTML)
    assert day == date(2026, 12, 3), day
    deliveries, pickups, applied, excluded = inv.build_rows(day, records)
    assert len(deliveries) == 1 and len(pickups) == 1, (
        len(deliveries), len(pickups))
    assert deliveries[0]["customer"] == "ACME"
    assert str(deliveries[0]["order"]) == "4"
    assert deliveries[0]["notes"] == "Order Set Up"
    assert pickups[0]["notes"] == "Same day Pickup"
    assert applied == [] and excluded == []
    payload = so.write_schedule_to_sheet(day, deliveries, pickups,
                                         dry_run=True)
    assert payload["title"] == "1203 Thursday", payload["title"]
    values = payload["values"]
    assert len(values) == 15 + 2 + 1, len(values)  # rows 1-15 + 2 + blank
    delivery_row = values[15]  # first data row (row 16)
    assert delivery_row[6] == "ACME", delivery_row
    assert str(delivery_row[12]) == "4", delivery_row
    assert delivery_row[13] == "Order Set Up", delivery_row
    assert delivery_row[9] == "Jordan Lee - 416-555-0101", delivery_row
    pickup_row = values[16]
    assert pickup_row[13] == "Same day Pickup", pickup_row
    assert pickup_row[11] == "Pick up", pickup_row
    reqs = payload["requests"]
    amber = [r for r in reqs if r.get("repeatCell", {}).get("cell", {})
             .get("userEnteredFormat", {}).get("backgroundColor")
             == so._AMBER]
    assert len(amber) == 1, len(amber)  # only the delivery has a Ready time
    assert any("setBasicFilter" in r for r in reqs)
    print("synthetic fixture OK: 1 delivery + 1 pickup, tab payload "
          "and Ready fill as expected")


def test_tab_title_never_overwrites():
    class FakeWS:
        def __init__(self, title):
            self.title = title

    class FakeBook:
        def __init__(self, titles):
            self._titles = titles

        def worksheets(self):
            return [FakeWS(t) for t in self._titles]

    title, suffixed = so.resolve_tab_title(
        FakeBook(["1117 Tuesday", "1118 Wednesday"]), "1119 Thursday")
    assert (title, suffixed) == ("1119 Thursday", False)
    title, suffixed = so.resolve_tab_title(
        FakeBook(["1117 Tuesday", "1118 Wednesday"]), "1118 Wednesday")
    assert (title, suffixed) == ("1118 Wednesday (2)", True)
    title, suffixed = so.resolve_tab_title(
        FakeBook(["1118 Wednesday", "1118 Wednesday (2)"]),
        "1118 Wednesday")
    assert (title, suffixed) == ("1118 Wednesday (3)", True)
    print("tab-name rule OK: existing tabs get (2), (3), never overwritten")


def test_reader_on_real_1118_tab():
    if not TAB_1118_JSON.exists():
        print("SKIP reader test: /tmp/tab_1118_grid.json not fetched yet "
              "(run the fetch command first)")
        return
    data = json.loads(TAB_1118_JSON.read_text())
    grid = data["sheets"][0]["data"][0].get("rowData", [])
    pairs = so._grid_to_row_pairs(grid)
    print(f"tab rows read: {len(pairs)}")
    # Run the shared core directly on the pairs (the live fetch needs
    # a client; the grid is already in hand).
    stats = {"files": 1, "rows_seen": 0, "red_skipped": 0,
             "duplicates_merged": 0, "already_picked_up": 0,
             "pickups": 0, "errors": []}
    pickups = convert._pickups_from_row_pairs(pairs, stats, set())
    stats["pickups"] = len(pickups)
    print("pickup lines from the 1118 tab:", len(pickups))
    print("stats:", stats)
    # Sanity: every pickup line is a black delivery row of the tab,
    # no red row leaked in, and no order appears twice.
    keys = [(p["Customer"], p["Address"], p["Floor, Room"]) for p in pickups]
    assert len(keys) == len(set(keys)), "duplicate pickup lines"
    assert all(p["Guest Count"] == "Pick up" for p in pickups)
    assert all(p["Notes"] == "Equipment Pickup" for p in pickups)
    print("reader OK on the real 1118 tab")


if __name__ == "__main__":
    test_dry_run_matches_excel()
    test_dry_run_synthetic_fixture()
    test_tab_title_never_overwrites()
    test_reader_on_real_1118_tab()
    print("ALL SHEET TESTS PASSED (real-data tests may have skipped)")
