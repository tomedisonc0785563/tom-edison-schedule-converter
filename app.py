"""Tom Edison Schedule Converter - window app.

A friendly face on convert.py and invoices_to_schedule.py: pick a
source file, click Submit, and the driver schedule lands as a new
tab in Tom's Google Sheet (same layout as the Excel schedule).
No terminal needed.

Two ways in:
  * Cover sheet PDF  ->  convert.py (OCR or text PDF) -> driver
    schedule or cover layout.
  * Invoices page source (.html, saved from Catertrax "print all
    invoices")  ->  invoices_to_schedule.py -> driver schedule, with
    the Event Contact's phone number, same-day pickups from the
    Delivery Charge text, and "Order Set Up" / "Staff on site" notes.

Either way, previous days' schedule files can be added: their orders
become red equipment-pickup lines at the bottom of the new schedule.

Run it with:
    python app.py
On Windows, double-clicking app.py also works (a black window flashes
up briefly while it runs). To run with no console window at all:
    pythonw app.py

It uses the same converters as convert.py and
invoices_to_schedule.py, so it needs the same setup: Python packages
from requirements.txt and Tesseract OCR installed (only the cover
sheet PDF needs Tesseract).
"""

import os
import platform
import subprocess
import sys
import threading
import traceback
import webbrowser
from pathlib import Path

# Make sure convert.py (same folder as this file) can be imported.
sys.path.insert(0, str(Path(__file__).resolve().parent))

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import convert  # noqa: E402  (needs the sys.path line above)
import invoices_to_schedule  # noqa: E402  (same folder)
import sheet_output  # noqa: E402  (same folder)


# -- look & feel -----------------------------------------------------------
NAVY = "#1F3864"        # header band
NAVY_SUB = "#C7D3E8"    # header subtitle
BG = "#F2F4F7"          # window background
CARD = "#FFFFFF"        # card background
BORDER = "#D8DEE6"      # card border
TEXT = "#1F2937"        # main text
MUTED = "#6B7280"       # small / secondary text
ACCENT = "#2563EB"      # Convert button
ACCENT_HOVER = "#1D4ED8"
ACCENT_PRESSED = "#1E40AF"
SUCCESS = "#15803D"
ERROR = "#B91C1C"
FONT = "Segoe UI"


def open_file(path):
    """Open a file with its normal program (Excel for .xlsx)."""
    if platform.system() == "Windows":
        os.startfile(path)  # noqa: S606 - path comes from our own converter
    elif platform.system() == "Darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Tom Edison Schedule Converter")
        self.geometry("620x780")
        self.minsize(560, 500)
        self.configure(bg=BG)
        self.input_path = None
        self.out_path = None
        self.sheet_result = None
        self.pickup_paths = []
        self.pickup_tabs = []

        self._style()

        # -- header band --------------------------------------------------
        header = tk.Frame(self, bg=NAVY)
        header.pack(fill="x")
        tk.Label(header, text="Tom Edison Schedule Converter",
                 font=(FONT, 15, "bold"), bg=NAVY, fg="white",
                 anchor="w").pack(fill="x", padx=20, pady=(14, 0))
        tk.Label(header, text="Cover sheet PDF or invoices page source  "
                 "\u2192  a new tab in your Google Sheet",
                 font=(FONT, 10), bg=NAVY, fg=NAVY_SUB,
                 anchor="w").pack(fill="x", padx=20, pady=(2, 14))

        # -- scrollable body -------------------------------------------
        # The cards below grew taller than the window (a pickup card was
        # added in v1.0), so at 620x580 the bottom half was cut off and
        # the window looked unchanged after an update. The body now
        # scrolls, so everything stays reachable on any screen size.
        self._canvas = tk.Canvas(self, bg=BG, highlightthickness=0)
        scroll = ttk.Scrollbar(self, orient="vertical",
                               command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self._canvas.pack(side="left", fill="both", expand=True)

        body = tk.Frame(self._canvas, bg=BG, padx=16, pady=14)
        self._canvas.create_window((0, 0), window=body, anchor="nw",
                                   tags="body")

        def _on_body_configure(event):
            self._canvas.configure(
                scrollregion=self._canvas.bbox("all"))

        def _on_canvas_configure(event):
            self._canvas.itemconfig("body", width=event.width)

        body.bind("<Configure>", _on_body_configure)
        self._canvas.bind("<Configure>", _on_canvas_configure)
        self._canvas.bind_all(
            "<MouseWheel>",
            lambda e: self._canvas.yview_scroll(
                int(-e.delta / 120), "units"))
        self._canvas.bind_all(
            "<Button-4>",
            lambda e: self._canvas.yview_scroll(-1, "units"))
        self._canvas.bind_all(
            "<Button-5>",
            lambda e: self._canvas.yview_scroll(1, "units"))

        # -- what are you converting? ------------------------------------
        mode_card = self._card(body)
        tk.Label(mode_card, text="WHAT ARE YOU CONVERTING?",
                 font=(FONT, 9, "bold"), bg=CARD, fg=MUTED,
                 anchor="w").pack(fill="x", pady=(0, 4))
        self.mode = tk.StringVar(value="cover")
        for text, value in (
                ("Cover sheet PDF  (the printed cover page)",
                 "cover"),
                ("Invoices page source  (Catertrax \"print all invoices\", "
                 "saved as .html)", "invoices")):
            tk.Radiobutton(mode_card, text=text, variable=self.mode,
                           value=value, font=(FONT, 10), bg=CARD,
                           fg=TEXT, activebackground=CARD,
                           selectcolor=CARD, anchor="w",
                           command=self._on_mode_change).pack(fill="x")

        # -- file card ----------------------------------------------------
        file_card = self._card(body)
        self.file_card_title = tk.Label(
            file_card, text="COVER SHEET PDF", font=(FONT, 9, "bold"),
            bg=CARD, fg=MUTED, anchor="w")
        self.file_card_title.pack(fill="x")
        self.file_label = tk.Label(
            file_card, text="No file chosen yet.",
            font=(FONT, 11), bg=CARD, fg=TEXT,
            wraplength=520, justify="left", anchor="w")
        self.file_label.pack(fill="x", pady=(4, 10))
        self.pick_btn = ttk.Button(file_card, text="Choose cover sheet PDF\u2026",
                                   command=self.choose_input,
                                   style="Secondary.TButton")
        self.pick_btn.pack(fill="x")

        # -- layout card (cover sheet only) -------------------------------
        fmt_card = self._card(body)
        tk.Label(fmt_card, text="EXCEL LAYOUT", font=(FONT, 9, "bold"),
                 bg=CARD, fg=MUTED, anchor="w").pack(fill="x", pady=(0, 4))
        self.fmt = tk.StringVar(value="driver")
        self.fmt_radios = []
        for text, value in (
                ("Driver schedule  (Driver, Customer, Order #, \u2026)",
                 "driver"),
                ("Cover sheet layout  (one column per field)", "cover")):
            rb = tk.Radiobutton(fmt_card, text=text, variable=self.fmt,
                                value=value, font=(FONT, 10), bg=CARD,
                                fg=TEXT, activebackground=CARD,
                                selectcolor=CARD,
                                anchor="w")
            rb.pack(fill="x")
            self.fmt_radios.append(rb)
        self.fmt_note = tk.Label(
            fmt_card, text="Invoices always make a driver schedule.",
            font=(FONT, 9), bg=CARD, fg=MUTED, anchor="w")
        self.fmt_note.pack(fill="x", pady=(4, 0))
        self.fmt_note.pack_forget()

        # -- previous days' schedules (equipment pickups) ---------------
        pick_card = self._card(body)
        tk.Label(pick_card, text="PREVIOUS DAYS' SCHEDULES  \u2014  "
                 "EQUIPMENT PICKUPS (OPTIONAL)",
                 font=(FONT, 9, "bold"), bg=CARD, fg=MUTED,
                 anchor="w").pack(fill="x")
        tk.Label(pick_card,
                 text="Black rows become red pickup lines at the bottom of "
                      "the new schedule. Rows already red are skipped, and "
                      "the same customer + address + floor/room is added "
                      "only once. Works for both: with the cover sheet and "
                      "with the invoices page source (where the same-day "
                      "pickups from the invoices come first, then these). "
                      "Pick the previous day from an Excel file, or from "
                      "a tab in the Google Sheet.",
                 font=(FONT, 9), bg=CARD, fg=MUTED, wraplength=500,
                 justify="left", anchor="w").pack(fill="x", pady=(2, 8))
        pick_btns = tk.Frame(pick_card, bg=CARD)
        pick_btns.pack(fill="x")
        self.pickup_add_btn = ttk.Button(
            pick_btns, text="Add previous schedule(s)\u2026",
            command=self.choose_pickups, style="Secondary.TButton")
        self.pickup_add_btn.pack(side="left", fill="x", expand=True)
        self.pickup_clear_btn = ttk.Button(
            pick_btns, text="Clear", command=self.clear_pickups,
            style="Secondary.TButton")
        self.pickup_clear_btn.pack(side="left", padx=(8, 0))
        self.pickup_sheet_btn = ttk.Button(
            pick_card,
            text="Add previous day(s) from the Google Sheet\u2026",
            command=self.choose_pickup_tabs, style="Secondary.TButton")
        self.pickup_sheet_btn.pack(fill="x", pady=(8, 0))
        self.pickup_label = tk.Label(
            pick_card, text="No previous schedules chosen.",
            font=(FONT, 10), bg=CARD, fg=TEXT,
            wraplength=500, justify="left", anchor="w")
        self.pickup_label.pack(fill="x", pady=(8, 0))

        # -- submit -------------------------------------------------------
        self.submit_btn = ttk.Button(
            body, text="Submit", command=self.start_convert,
            style="Accent.TButton", state="disabled")
        self.submit_btn.pack(fill="x", pady=(4, 0))

        # -- details log --------------------------------------------------
        tk.Label(body, text="DETAILS", font=(FONT, 9, "bold"),
                 bg=BG, fg=MUTED, anchor="w").pack(fill="x", pady=(8, 4))
        self.log = tk.Text(body, height=5, font=(FONT, 10),
                           bg=CARD, fg=TEXT, state="disabled", wrap="word",
                           highlightthickness=1, highlightbackground=BORDER,
                           relief="flat", padx=8, pady=6)
        self.log.pack(fill="both", expand=True)

        self.open_btn = ttk.Button(
            body, text="Open the Google Sheet",
            command=self.open_output, style="Secondary.TButton",
            state="disabled")
        self.open_btn.pack(fill="x", pady=(10, 0))

        # Status line at the very bottom of the window: "converting...."
        # while it works, "finished" once the Excel file is ready.
        self.status = tk.Label(
            body, text="", font=(FONT, 10, "bold"),
            bg=BG, fg=TEXT, wraplength=560, justify="left", anchor="w")
        self.status.pack(fill="x", pady=(10, 0))

        footer = tk.Label(
            body, text="Runs offline on your computer  \u2022  v1.4",
            font=(FONT, 9), bg=BG, fg=MUTED, anchor="w")
        footer.pack(fill="x", pady=(10, 0))

        # Size the window to the content (header + everything in the
        # body), capped at the screen height - on a short screen the
        # body scrolls instead of cutting the bottom half off.
        self.update_idletasks()
        content_h = header.winfo_reqheight() + body.winfo_reqheight()
        scr_h = self.winfo_screenheight()
        self.geometry(f"620x{min(content_h, max(560, scr_h - 60))}")

    # -- styling -----------------------------------------------------------
    def _style(self):
        style = ttk.Style(self)
        try:
            # "clam" lets us colour buttons; fall back to the native
            # theme if it is ever unavailable.
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Accent.TButton",
                        font=(FONT, 11, "bold"),
                        background=ACCENT, foreground="white",
                        borderwidth=0, padding=(10, 12))
        style.map("Accent.TButton",
                  background=[("active", ACCENT_HOVER),
                              ("pressed", ACCENT_PRESSED),
                              ("disabled", "#93B4F5")],
                  foreground=[("disabled", "white")])
        style.configure("Secondary.TButton",
                        font=(FONT, 10, "bold"),
                        background=CARD, foreground=NAVY,
                        borderwidth=1, padding=(10, 9))
        style.map("Secondary.TButton",
                  background=[("active", "#E8EDF5"),
                              ("pressed", "#D8DEE6")],
                  foreground=[("disabled", MUTED)])

    def _card(self, parent):
        """A white card with a thin border and roomy padding."""
        card = tk.Frame(parent, bg=CARD, highlightthickness=1,
                        highlightbackground=BORDER)
        card.pack(fill="x", pady=(0, 12))
        inner = tk.Frame(card, bg=CARD)
        inner.pack(fill="x", padx=14, pady=12)
        return inner

    # -- helpers ---------------------------------------------------------
    def say(self, text):
        """Append a line to the log box."""
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def set_status(self, text, kind="info"):
        colour = {"info": TEXT, "success": SUCCESS,
                  "error": ERROR}.get(kind, TEXT)
        self.status.configure(text=text, fg=colour)

    # -- actions ---------------------------------------------------------
    def _on_mode_change(self):
        """Switching between cover sheet and invoices resets the
        chosen file; the layout choice only applies to cover sheets
        (invoices always make a driver schedule)."""
        self.input_path = None
        self.out_path = None
        self.sheet_result = None
        self.file_label.configure(text="No file chosen yet.")
        self.submit_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.set_status("")
        if self.mode.get() == "invoices":
            self.file_card_title.configure(
                text="INVOICES PAGE SOURCE (.HTML)")
            self.pick_btn.configure(
                text="Choose invoices page source\u2026")
            for rb in self.fmt_radios:
                rb.configure(state="disabled")
            self.fmt_note.pack(fill="x", pady=(4, 0))
        else:
            self.file_card_title.configure(text="COVER SHEET PDF")
            self.pick_btn.configure(text="Choose cover sheet PDF\u2026")
            for rb in self.fmt_radios:
                rb.configure(state="normal")
            self.fmt_note.pack_forget()

    def choose_input(self):
        if self.mode.get() == "invoices":
            path = filedialog.askopenfilename(
                title="Choose the invoices page source",
                filetypes=[("HTML files", "*.html;*.htm"),
                           ("All files", "*.*")])
        else:
            path = filedialog.askopenfilename(
                title="Choose a cover sheet PDF",
                filetypes=[("PDF files", "*.pdf"),
                           ("All files", "*.*")])
        if not path:
            return
        self.input_path = Path(path)
        self.file_label.configure(text=f"{self.input_path.name}")
        self.submit_btn.configure(state="normal")
        self.open_btn.configure(state="disabled")
        self.out_path = None
        self.set_status("")
        self.say(f"Picked {self.input_path.name}")

    def choose_pickups(self):
        paths = filedialog.askopenfilenames(
            title="Choose previous days' schedule files",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
        for p in paths:
            if p not in self.pickup_paths:
                self.pickup_paths.append(p)
        self._refresh_pickup_label()

    def choose_pickup_tabs(self):
        """Pick previous days' tabs from the Google Sheet."""
        try:
            titles = sheet_output.list_tabs()
        except Exception as exc:  # noqa: BLE001 - show plainly
            messagebox.showerror(
                "Google Sheet",
                "Could not list the tabs in your Google Sheet:\n\n"
                f"{exc}")
            return
        dialog = tk.Toplevel(self)
        dialog.title("Previous days' tabs")
        dialog.transient(self)
        dialog.grab_set()
        tk.Label(dialog, text="Pick the previous days' tabs "
                 "(most recent first):",
                 font=(FONT, 10), anchor="w").pack(
                     fill="x", padx=14, pady=(12, 4))
        listbox = tk.Listbox(dialog, selectmode="multiple",
                             font=(FONT, 10), width=40,
                             height=min(14, max(4, len(titles))))
        for title in titles:
            listbox.insert("end", title)
        listbox.pack(fill="both", expand=True, padx=14)

        def _ok():
            for i in listbox.curselection():
                title = titles[i]
                if title not in self.pickup_tabs:
                    self.pickup_tabs.append(title)
            self._refresh_pickup_label()
            dialog.destroy()

        ttk.Button(dialog, text="Add", command=_ok,
                   style="Accent.TButton").pack(fill="x", padx=14, pady=12)
        dialog.wait_window()

    def clear_pickups(self):
        self.pickup_paths = []
        self.pickup_tabs = []
        self._refresh_pickup_label()

    def _refresh_pickup_label(self):
        parts = []
        if self.pickup_paths:
            names = [Path(p).name for p in self.pickup_paths]
            shown = ", ".join(names[:3])
            extra = (f" (+{len(names) - 3} more)"
                     if len(names) > 3 else "")
            parts.append(f"{len(names)} file(s): {shown}{extra}")
        if self.pickup_tabs:
            shown = ", ".join(self.pickup_tabs[:3])
            extra = (f" (+{len(self.pickup_tabs) - 3} more)"
                     if len(self.pickup_tabs) > 3 else "")
            parts.append(f"{len(self.pickup_tabs)} Google Sheet tab(s): "
                         f"{shown}{extra}")
        self.pickup_label.configure(
            text="; ".join(parts) if parts else
            "No previous schedules chosen.")

    def start_convert(self):
        if not self.input_path:
            return
        if (self.mode.get() == "cover" and self.pickup_paths
                and self.fmt.get() == "cover"):
            # Pickup lines only exist in the driver schedule. Stop and
            # ask, instead of silently skipping the pickup files the
            # user took the trouble to add.
            switch = messagebox.askyesno(
                "Pickup lines need the driver schedule",
                "You added previous schedule(s) for equipment pickups, "
                "but the layout is set to \"Cover sheet layout\".\n\n"
                "Pickup lines are only added to the driver schedule.\n\n"
                "Switch to Driver schedule and continue?")
            if switch:
                self.fmt.set("driver")
            else:
                return
        self.submit_btn.configure(state="disabled")
        self.pick_btn.configure(state="disabled")
        self.pickup_add_btn.configure(state="disabled")
        self.pickup_clear_btn.configure(state="disabled")
        self.pickup_sheet_btn.configure(state="disabled")
        self.open_btn.configure(state="disabled")
        self.set_status("converting....")
        self.say(f"Converting {self.input_path.name}\u2026")
        thread = threading.Thread(target=self.do_convert, daemon=True)
        thread.start()

    # -- previous days' pickups, from files and/or Sheet tabs --------
    def _collect_cover_pickups(self):
        """Pickup lines from previous days' Excel files and/or Google
        Sheet tabs. Returns (pickups, stats)."""
        pickups, stats = [], None
        if self.pickup_paths:
            pickups, stats = convert.pickups_from_schedules(
                self.pickup_paths)
        if self.pickup_tabs:
            try:
                client = sheet_output.get_client()
            except Exception as exc:  # noqa: BLE001 - warn, keep going
                if stats is None:
                    stats = {"files": 0, "rows_seen": 0, "red_skipped": 0,
                             "duplicates_merged": 0, "already_picked_up": 0,
                             "pickups": 0, "errors": []}
                stats["errors"].append(f"Google Sheet tabs: {exc}")
            else:
                tab_pickups, tab_stats = \
                    sheet_output.pickups_from_sheet_tabs(
                        client, self.pickup_tabs)
                if stats is None:
                    stats = tab_stats
                    pickups = tab_pickups
                else:
                    have = {(convert._dedupe_part(r.get("Customer")),
                             convert._dedupe_part(r.get("Address")),
                             convert._dedupe_part(r.get("Floor, Room")))
                            for r in pickups}
                    kept = []
                    for r in tab_pickups:
                        key = (convert._dedupe_part(r.get("Customer")),
                               convert._dedupe_part(r.get("Address")),
                               convert._dedupe_part(r.get("Floor, Room")))
                        if key in have:
                            tab_stats["duplicates_merged"] += 1
                            continue
                        have.add(key)
                        kept.append(r)
                    for k in ("files", "rows_seen", "red_skipped",
                              "duplicates_merged", "already_picked_up"):
                        stats[k] += tab_stats[k]
                    stats["errors"].extend(tab_stats["errors"])
                    pickups.extend(kept)
                stats["pickups"] = len(pickups)
        return pickups, stats

    def _collect_invoice_pickups(self, same_day_pickups):
        """Previous days' pickup lines for the invoices flow, from
        files and/or Sheet tabs. Returns (pickups, stats)."""
        extra, stats = [], None
        if self.pickup_paths:
            extra, stats = invoices_to_schedule.previous_day_pickups(
                self.pickup_paths, same_day_pickups)
        if self.pickup_tabs:
            try:
                client = sheet_output.get_client()
            except Exception as exc:  # noqa: BLE001 - warn, keep going
                if stats is None:
                    stats = {"files": 0, "rows_seen": 0, "red_skipped": 0,
                             "duplicates_merged": 0, "already_picked_up": 0,
                             "pickups": 0, "errors": []}
                stats["errors"].append(f"Google Sheet tabs: {exc}")
            else:
                tab_extra, tab_stats = \
                    sheet_output.previous_day_pickups_from_tabs(
                        client, self.pickup_tabs,
                        same_day_pickups + extra)
                if stats is None:
                    stats = tab_stats
                else:
                    for k in ("files", "rows_seen", "red_skipped",
                              "duplicates_merged", "already_picked_up"):
                        stats[k] += tab_stats[k]
                    stats["errors"].extend(tab_stats["errors"])
                extra.extend(tab_extra)
                stats["pickups"] = len(extra)
        return extra, stats

    # -- where the schedule goes: Google Sheet, Excel if that fails --
    def _output_cover(self, out_rows, red_rows, sheet_date):
        """Driver schedule -> a new tab in the Google Sheet. If that
        fails (not signed in, no internet, ...), the Excel file is
        saved instead, so the schedule is never lost. Returns
        (sheet_result, sheet_error, out_path_or_None)."""
        try:
            result = sheet_output.write_cover_schedule_to_sheet(
                sheet_date, out_rows, red_rows,
                fallback_stem=self.input_path.stem)
            return result, None, None
        except Exception as exc:  # noqa: BLE001 - fall back to Excel
            out = self.input_path.with_name(
                convert.driver_schedule_name(
                    sheet_date, self.input_path.stem))
            convert.write_excel(out_rows, out, convert.DRIVER_COLUMNS,
                                red_rows=red_rows)
            return None, str(exc), out

    def _output_invoices(self, day, deliveries, pickups, extra_pickups):
        """Invoices schedule -> a new tab, Excel if that fails."""
        try:
            result = sheet_output.write_schedule_to_sheet(
                day, deliveries, pickups, extra_pickups=extra_pickups)
            return result, None, None
        except Exception as exc:  # noqa: BLE001 - fall back to Excel
            out = self.input_path.with_name(
                "Driver's Schedule R-A - "
                f"{invoices_to_schedule.sheet_name_for(day)}.xlsx")
            invoices_to_schedule.write_schedule(
                day, deliveries, pickups, out,
                extra_pickups=extra_pickups)
            return None, str(exc), out

    def _enable_buttons(self):
        self.submit_btn.configure(state="normal")
        self.pick_btn.configure(state="normal")
        self.pickup_add_btn.configure(state="normal")
        self.pickup_clear_btn.configure(state="normal")
        self.pickup_sheet_btn.configure(state="normal")
        self.open_btn.configure(state="normal")

    def _open_result(self, out, sheet_result):
        """Open what was just made: the new tab in the browser, or
        the Excel file when that is what was saved."""
        if sheet_result is not None:
            try:
                webbrowser.open(sheet_result["url"])
                self.say("Opened the new tab in your Google Sheet.")
            except Exception as exc:  # noqa: BLE001 - best-effort
                self.say(f"Could not open the sheet by itself ({exc}) - "
                         f"use the button below.")
        elif out is not None:
            try:
                open_file(out)
                self.say("Opened the Excel sheet.")
            except Exception as exc:  # noqa: BLE001 - best-effort
                self.say(f"Could not open the file by itself ({exc}) - "
                         f"use the button below.")

    def do_convert(self):
        """Runs in a background thread; talks to the UI via after()."""
        try:
            if self.mode.get() == "invoices":
                self.do_convert_invoices()
                return
            fmt = self.fmt.get()
            rows, used_ocr, pages = convert.convert_pdf(self.input_path)
            sheet_date = rows[0].get("Date", "") if rows else ""
            red_rows = set()
            pickup_stats = None
            sheet_result, sheet_error, out = None, None, None
            if fmt == "driver":
                out_rows = [convert.to_driver_row(r) for r in rows]
                if self.pickup_paths or self.pickup_tabs:
                    pickups, pickup_stats = self._collect_cover_pickups()
                    red_rows = set(range(len(out_rows),
                                        len(out_rows) + len(pickups)))
                    out_rows.extend(pickups)
                sheet_result, sheet_error, out = self._output_cover(
                    out_rows, red_rows, sheet_date)
            else:
                # The cover layout does not match the Sheet's tabs,
                # so it still saves as an Excel file.
                out_rows = rows
                columns = convert.COVER_COLUMNS
                out = self.input_path.with_suffix(".xlsx")
                if self.pickup_paths or self.pickup_tabs:
                    pickup_stats = {"skipped_cover": True}
                convert.write_excel(out_rows, out, columns,
                                    red_rows=red_rows)
            flagged = [r for r in rows if r.get("Check")]
            self.after(0, lambda: self.done_convert(
                out, rows, pages, used_ocr, flagged, pickup_stats,
                sheet_result=sheet_result, sheet_error=sheet_error))
        except Exception as exc:  # noqa: BLE001 - show any failure plainly
            detail = "".join(traceback.format_exception_only(type(exc), exc))
            self.after(0, lambda: self.fail_convert(detail))

    def do_convert_invoices(self):
        """Invoices page source -> driver schedule, in the thread."""
        day, records = invoices_to_schedule.parse_invoices(self.input_path)
        if day is None:
            raise ValueError(
                "Could not find the invoice date ('Invoices for "
                "MM/DD/YYYY') in the page source.")
        deliveries, pickups, applied, excluded = \
            invoices_to_schedule.build_rows(day, records)
        extra_pickups, pickup_stats = [], None
        if self.pickup_paths or self.pickup_tabs:
            extra_pickups, pickup_stats = \
                self._collect_invoice_pickups(pickups)
        sheet_result, sheet_error, out = self._output_invoices(
            day, deliveries, pickups, extra_pickups)
        flagged = [r for r in deliveries + pickups + extra_pickups
                   if r.get("review")]
        self.after(0, lambda: self.done_invoices(
            out, len(records), deliveries, pickups, extra_pickups,
            applied, excluded, flagged, pickup_stats,
            sheet_result=sheet_result, sheet_error=sheet_error))

    def done_invoices(self, out, n_invoices, deliveries, pickups,
                      extra_pickups, applied, excluded, flagged,
                      pickup_stats=None, sheet_result=None,
                      sheet_error=None):
        self.out_path = out
        self.sheet_result = sheet_result
        if sheet_result is not None:
            self.say(f"Done: {n_invoices} invoices  \u2192  "
                     f"{len(deliveries)} deliveries, {len(pickups)} "
                     f"same-day pickup(s), {len(extra_pickups)} pickup "
                     f"line(s) from previous schedule(s)  \u2192  new tab "
                     f"'{sheet_result['title']}' in your Google Sheet.")
            if sheet_result["suffixed"]:
                self.say("  (A tab with that day's name already existed, "
                         "so the new one got a (2) — the old tab was left "
                         "alone.)")
        else:
            self.say(f"Done: {n_invoices} invoices  \u2192  "
                     f"{len(deliveries)} deliveries, {len(pickups)} same-day "
                     f"pickup(s), {len(extra_pickups)} pickup line(s) from "
                     f"previous schedule(s)  \u2192  {out.name}")
            if sheet_error:
                self.say("  Google Sheets did not work, so the Excel "
                         f"file was saved instead: {sheet_error}")
        for note in applied:
            self.say(f"  filled in: {note}")
        for rec, reason in excluded:
            self.say(f"  skipped {rec['order_name']}: {reason}")
        if pickup_stats is not None:
            self.say(f"Pickups: {pickup_stats['pickups']} line(s) added "
                     f"from {pickup_stats['files']} previous schedule(s) "
                     f"({pickup_stats['red_skipped']} red row(s) skipped, "
                     f"{pickup_stats['duplicates_merged']} duplicate(s) "
                     f"merged, {pickup_stats['already_picked_up']} "
                     f"already picked up same-day).")
            for err in pickup_stats["errors"]:
                self.say(f"  pickup warning: {err}")
        if flagged:
            self.say(f"ATTENTION: {len(flagged)} row(s) flagged REVIEW - "
                     f"check the REVIEW column before using the sheet:")
            for r in flagged:
                self.say(f"  \u2022 {r.get('customer')} "
                         f"#{r.get('order')}: {r.get('review')}")
        else:
            self.say("No rows flagged - good to use as is.")
        self._enable_buttons()
        self.open_btn.configure(
            text="Open the Google Sheet" if sheet_result is not None
            else "Open the Excel sheet")
        self._open_result(out, sheet_result)
        self.set_status("finished", kind="success")

    def done_convert(self, out, rows, pages, used_ocr, flagged,
                     pickup_stats=None, sheet_result=None,
                     sheet_error=None):
        self.out_path = out
        self.sheet_result = sheet_result
        mode = "OCR (image PDF)" if used_ocr else "text PDF"
        if sheet_result is not None:
            self.say(f"Done: {len(rows)} orders ({mode})  \u2192  new tab "
                     f"'{sheet_result['title']}' in your Google Sheet.")
            if sheet_result["suffixed"]:
                self.say("  (A tab with that day's name already existed, "
                         "so the new one got a (2) — the old tab was left "
                         "alone.)")
        else:
            self.say(f"Done: {len(rows)} orders ({mode})  \u2192  {out.name}")
            if sheet_error:
                self.say("  Google Sheets did not work, so the Excel "
                         f"file was saved instead: {sheet_error}")
        if pickup_stats is not None:
            if pickup_stats.get("skipped_cover"):
                self.say("Note: pickup lines are only added to the driver "
                         "schedule, so the previous schedules were not "
                         "used with the cover layout.")
            else:
                self.say(f"Pickups: {pickup_stats['pickups']} line(s) "
                         f"added from {pickup_stats['files']} previous "
                         f"schedule(s) "
                         f"({pickup_stats['red_skipped']} red row(s) "
                         f"skipped, "
                         f"{pickup_stats['duplicates_merged']} "
                         f"duplicate(s) merged, "
                         f"{pickup_stats['already_picked_up']} already "
                         f"picked up same-day).")
                for err in pickup_stats["errors"]:
                    self.say(f"  pickup warning: {err}")
        if flagged:
            self.say(f"ATTENTION: {len(flagged)} row(s) flagged REVIEW "
                     f"- check the Check column before using the sheet:")
            for r in flagged:
                self.say(f"  \u2022 Order {r.get('Order No')}: "
                         f"{r.get('Check')}")
        else:
            self.say("No rows flagged - good to use as is.")
        self._enable_buttons()
        self.open_btn.configure(
            text="Open the Google Sheet" if sheet_result is not None
            else "Open the Excel sheet")
        self._open_result(out, sheet_result)
        self.set_status("finished", kind="success")

    def fail_convert(self, detail):
        self.set_status("Conversion failed - see below.", kind="error")
        self.say("Something went wrong:")
        self.say(detail.strip())
        if "tesseract" in detail.lower():
            self.say("Tesseract OCR is not installed or not on the PATH. "
                     "Install it (see README.md), then try again.")
        self.submit_btn.configure(state="normal")
        self.pick_btn.configure(state="normal")
        self.pickup_add_btn.configure(state="normal")
        self.pickup_clear_btn.configure(state="normal")
        self.pickup_sheet_btn.configure(state="normal")

    def open_output(self):
        """Open the new tab in the browser, or the Excel file when
        that is what was saved."""
        if self.sheet_result is not None:
            try:
                webbrowser.open(self.sheet_result["url"])
            except Exception as exc:  # noqa: BLE001 - report plainly
                messagebox.showerror("Could not open the sheet", str(exc))
        elif self.out_path and self.out_path.exists():
            try:
                open_file(self.out_path)
            except Exception as exc:  # noqa: BLE001 - report plainly
                messagebox.showerror("Could not open the file", str(exc))
        else:
            messagebox.showinfo("No file yet",
                                "Convert a PDF first, then open the sheet.")


if __name__ == "__main__":
    App().mainloop()
