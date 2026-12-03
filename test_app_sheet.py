"""Headless app tests for the Google Sheets output (v1.3).

Run from the cover-sheet-converter folder, under Xvfb (the window
needs a display):
    xvfb-run -a .venv/bin/python test_app_sheet.py

1. Invoices mode with no credentials.json: the Sheet write fails,
   the app falls back to the Excel file and says why.
2. Invoices mode with the Sheet write stubbed to succeed: the log
   names the new tab and the button offers the Google Sheet.
3. Cover mode, driver layout, no credentials: same Excel fallback.

The invoices tests use the real Nov 18 page source when it is
present, and the fictional fixture in tests/fixtures/ otherwise.
The cover test skips itself when the real Nov 11 PDF is not present
(it holds real order data and is not in the repo).
"""

import sys
import tkinter as tk
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import app as appmod  # noqa: E402
import sheet_output  # noqa: E402

HERE = Path(__file__).resolve().parent
NOV18_HTML = (Path.home() / "workspace/user/files/view-source_https___"
              "gourmetcuisine.catertrax.com_shopa_print_all_invoices.asp"
              "_type_invoices_date_11_18_2026.html")
NOV11_PDF = Path.home() / "workspace/user/files/Cover_Sheets-2.pdf"
FIXTURE_HTML = HERE / "tests" / "fixtures" / "invoices_sample.html"


def _invoices_input():
    """Real Nov 18 page source when present, else the fictional
    fixture — the app tests only need a parseable invoices file."""
    return NOV18_HTML if NOV18_HTML.exists() else FIXTURE_HTML


def _pump(app, ms=2000):
    app.update()
    app.after(ms, app.quit)
    app.mainloop()
    app.update()


def _log_text(app):
    app.log.configure(state="normal")
    text = app.log.get("1.0", "end")
    app.log.configure(state="disabled")
    return text


def test_invoices_fallback():
    app = appmod.App()
    app.withdraw()
    app.mode.set("invoices")
    app.input_path = _invoices_input()
    app.file_label.configure(text=app.input_path.name)
    app.do_convert_invoices()
    _pump(app)
    log = _log_text(app)
    assert "Google Sheets did not work" in log, log
    assert "credentials.json is missing" in log, log
    assert app.out_path is not None and app.out_path.exists(), app.out_path
    assert app.sheet_result is None
    assert app.status.cget("text") == "finished"
    assert app.open_btn.cget("text") == "Open the Excel sheet"
    print("invoices fallback OK ->", app.out_path.name)
    app.out_path.unlink()
    app.destroy()


def test_invoices_sheet_success():
    real = sheet_output.write_schedule_to_sheet
    sheet_output.write_schedule_to_sheet = lambda *a, **k: {
        "title": "1118 Wednesday", "suffixed": False,
        "url": "https://docs.google.com/spreadsheets/d/fake/edit#gid=123"}
    appmod.sheet_output.write_schedule_to_sheet = \
        sheet_output.write_schedule_to_sheet
    try:
        app = appmod.App()
        app.withdraw()
        app.mode.set("invoices")
        app.input_path = _invoices_input()
        app.do_convert_invoices()
        _pump(app)
        log = _log_text(app)
        assert "new tab '1118 Wednesday' in your Google Sheet" in log, log
        assert app.sheet_result is not None
        assert app.sheet_result["title"] == "1118 Wednesday"
        assert app.open_btn.cget("text") == "Open the Google Sheet"
        assert app.status.cget("text") == "finished"
        print("invoices Sheet success OK -> tab '1118 Wednesday'")
        app.destroy()
    finally:
        sheet_output.write_schedule_to_sheet = real
        appmod.sheet_output.write_schedule_to_sheet = real


def test_cover_driver_fallback():
    if not NOV11_PDF.exists():
        print("SKIP cover fallback test: the real Nov 11 PDF is not "
              "present (it holds real order data and is not in the repo)")
        return
    app = appmod.App()
    app.withdraw()
    app.mode.set("cover")
    app.fmt.set("driver")
    app.input_path = NOV11_PDF
    app.do_convert()
    _pump(app)
    log = _log_text(app)
    assert "Google Sheets did not work" in log, log
    assert app.out_path is not None and app.out_path.exists(), app.out_path
    assert app.sheet_result is None
    print("cover driver fallback OK ->", app.out_path.name)
    app.out_path.unlink()
    app.destroy()


if __name__ == "__main__":
    test_invoices_fallback()
    test_invoices_sheet_success()
    test_cover_driver_fallback()
    print("ALL APP SHEET TESTS PASSED")
