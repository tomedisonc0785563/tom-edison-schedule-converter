"""Build sample_output.xlsx from fictional cover-sheet rows.

The rows are invented sample data (fake names, addresses and order
numbers) in the same shape as a real Catertrax cover sheet, so the
sample shows the exact Excel layout the converter produces — including
the interesting cases: a lone single-digit guest count, a row with no
address (flagged REVIEW), and a "Shipped By" fallback. The converter
itself (convert.py) reads real rows by OCR at run time; this file is
only a demo of the output format. Never put real order data here.
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from convert import write_excel, to_driver_row, DRIVER_COLUMNS

DATE = "Friday, October 2, 2026"

ROWS = [
    {"Date": DATE, "Order No": "7000001", "Event Contact": "Jordan Lee",
     "Food Ready": "5:45 AM", "Ship Time": "6:15 AM", "Arrival Time": "6:45 AM",
     "Guest Count": "98", "Address": "100 Example Street", "City": "Toronto",
     "Postal Code": "M5V 1A1", "Floor": "10",
     "Event Name": "FRI #4 ACME AM", "Day Number": "FRI #4 ACME AM",
     "Sales Person": "Alex"},
    {"Date": DATE, "Order No": "7000002", "Event Contact": "Priya Nair",
     "Food Ready": "6:15 AM", "Ship Time": "6:45 AM", "Arrival Time": "7:30 AM",
     "Guest Count": "100", "Address": "250 Demo Avenue, Suite 1600",
     "City": "Toronto", "Postal Code": "M4W 3M5",
     "Day Number": "FRI #10 NORTHWIND FRUIT", "Sales Person": "Sam"},
    {"Date": DATE, "Order No": "7000003", "Event Contact": "Priya Nair",
     "Shipped By": "Northwind Catering Inc.", "Food Ready": "6:30 AM",
     "Ship Time": "7:00 AM", "Arrival Time": "7:30 AM", "Guest Count": "100",
     "Address": "250 Demo Avenue, Suite 1600", "City": "Toronto",
     "Postal Code": "M4W 3M5", "Day Number": "FRI #1A NORTHWIND SALAD",
     "Sales Person": "Sam"},
    {"Date": DATE, "Order No": "7000004", "Event Contact": "Sam Carter",
     "Shipped By": "Bluebird", "Food Ready": "6:45 AM", "Ship Time": "7:15 AM",
     "Arrival Time": "7:45 AM", "Guest Count": "20",
     "Address": "75 Sample Road", "City": "Toronto",
     "Postal Code": "M5T 2C7", "Day Number": "FRI # BLUEBIRD AM",
     "Sales Person": "Sam"},
    {"Date": DATE, "Order No": "7000005", "Event Contact": "Alex Morgan",
     "Food Ready": "7:00 AM", "Ship Time": "7:30 AM", "Arrival Time": "8:30 AM",
     "Guest Count": "30", "Address": "400 Fiction Drive", "City": "Pickering",
     "Postal Code": "L1W 0B9", "Day Number": "FRI #8 HARBOR",
     "Sales Person": "Riley"},
    {"Date": DATE, "Order No": "7000006", "Event Contact": "Alex Morgan",
     "Food Ready": "9:00 AM", "Ship Time": "9:30 AM",
     "Arrival Time": "10:30 AM", "Guest Count": "20",
     "Address": "400 Fiction Drive", "City": "Pickering",
     "Postal Code": "L1W 0B9", "Event Name": "Lunch",
     "Day Number": "FRI #8 HARBOR", "Sales Person": "Riley"},
    {"Date": DATE, "Order No": "7000007", "Event Contact": "Jordan Lee",
     "Food Ready": "9:15 AM", "Ship Time": "9:45 AM",
     "Arrival Time": "10:15 AM", "Guest Count": "9",
     "Address": "100 Example Street", "City": "Toronto",
     "Postal Code": "M5V 1A1", "Floor": "10",
     "Event Name": "FRI #6 ACME G&G", "Day Number": "FRI #6 ACME G&G",
     "Sales Person": "Alex"},
    {"Date": DATE, "Order No": "7000008", "Event Contact": "Jordan Lee",
     "Food Ready": "9:15 AM", "Ship Time": "9:45 AM",
     "Arrival Time": "10:15 AM", "Guest Count": "170",
     "Address": "100 Example Street", "City": "Toronto",
     "Postal Code": "M5V 1A1", "Floor": "10",
     "Event Name": "FRI #5 ACME PM", "Day Number": "FRI #5 ACME PM",
     "Sales Person": "Alex"},
    {"Date": DATE, "Order No": "7000009", "Event Contact": "Priya Nair",
     "Shipped By": "Northwind Catering Inc.", "Food Ready": "9:30 AM",
     "Ship Time": "10:00 AM", "Arrival Time": "10:45 AM", "Guest Count": "100",
     "Address": "250 Demo Avenue, Suite 1600", "City": "Toronto",
     "Postal Code": "M4W 3M5", "Day Number": "FRI #1 NORTHWIND LUNCH",
     "Sales Person": "Sam"},
    {"Date": DATE, "Order No": "7000010", "Event Contact": "Test Kitchen",
     "Food Ready": "11:00 AM", "Ship Time": "11:15 AM",
     "Arrival Time": "11:30 AM", "Guest Count": "25",
     "Day Number": "FRI #2 SUMMIT", "Sales Person": "Casey",
     "Check": "REVIEW: missing Address"},
    {"Date": DATE, "Order No": "7000011", "Event Contact": "Riley Chen",
     "Food Ready": "12:00 PM", "Ship Time": "12:30 PM",
     "Arrival Time": "1:00 PM", "Guest Count": "70",
     "Address": "88 College Street", "City": "Toronto",
     "Postal Code": "M5G 0C6", "Floor": "10th floor",
     "Room #": "West Winter Gardens", "Day Number": "FRI #7 EVERGREEN",
     "Sales Person": "Riley"},
    {"Date": DATE, "Order No": "7000012", "Event Contact": "Chris Lane",
     "Food Ready": "5:30 PM", "Ship Time": "6:00 PM", "Arrival Time": "6:30 PM",
     "Guest Count": "11", "Address": "30 Mercer Street",
     "City": "Toronto", "Postal Code": "M5V 1H3",
     "Floor": "Hotel lobby", "Room #": "lobby",
     "Event Name": "Club Med", "Day Number": "FRI #11 CASCADE",
     "Sales Person": "Sam"},
]

if __name__ == "__main__":
    out = Path(__file__).parent / "sample_output.xlsx"
    write_excel([to_driver_row(r) for r in ROWS], out, DRIVER_COLUMNS)
    print(f"Wrote {len(ROWS)} rows (driver format) -> {out}")
