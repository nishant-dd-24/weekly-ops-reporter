"""Write the three sample exports to ./samples.

The rows are spelled out rather than random, so every run produces identical files. All
customers are fictional. The defects are the kinds found in hand-edited order exports:
mixed date formats, currency strings, stray spaces, mixed casing, blank lines, repeated
order IDs and a negative amount.
"""

import csv
from pathlib import Path

SAMPLES_DIR = Path(__file__).resolve().parent.parent / "samples"

DISTRICT = "Redwood County Unified School District, Facilities and Maintenance Office"

EMPTY_LINE: tuple[str, ...] = ()
EMPTY_CELLS = ("", "", "", "", "", "")
SPACES_ONLY = ("  ", "", " ", "", "", "  ")

CURRENT_WEEK = [
    (" Order_ID ", "Order_Date", "CUSTOMER", "Sku", " Amount", "STATUS "),
    # Stalled: still pending 8 and 7 days before 2026-12-23
    ("SO-10421", "12/15/2026", "Tidewater Freight Services", "FUR-1002", "$1,498.00", "PENDING"),
    ("SO-10424", "16-Dec-2026", DISTRICT, "CLN-4002", "$1,196.00", " pending "),
    ("SO-10425", "12/17/2026", "Maple Street Books", "BRK-3001", "$61.50", "Shipped"),
    ("SO-10426", "2026-12-17", "Harborview Dental Group", "BRK-3001", "$184.50", "Shipped"),
    ("SO-10427", "12/17/2026", "Cedar & Pine Architects", "ELC-2001", "$1,250.00", "  shipped "),
    ("SO-10428", "17-Dec-2026", "Lakeshore Veterinary Clinic", "cln-4001", "96.00", "SHIPPED"),
    EMPTY_LINE,
    # Pending for exactly 5 days, which is still within the limit
    ("SO-10429", "2026-12-18", "Summit Ridge Credit Union", "FUR-1001", "$1,316.00", "PENDING"),
    ("SO-10430", "12/18/2026", " Ironside Machine Works", "OFC-5002", "$447.00", "shipped"),
    ("SO-10431", "18-Dec-2026", "Northgate Physical Therapy", "BRK-3002", "$72.25", "Shipped "),
    # Exported twice, unchanged
    ("SO-10432", "2026-12-18", "Bluebonnet Learning Center", "OFC-5001", "$239.94", "SHIPPED"),
    ("SO-10432", "2026-12-18", "Bluebonnet Learning Center", "OFC-5001", "$239.94", "SHIPPED"),
    ("SO-10433", "12/19/2026", "Maple Street Books", "ELC-2002", "$159.98", " Cancelled"),
    ("SO-10434", "19-Dec-2026", "Harborview Dental Group", "ELC-2001", "$625.00", "Shipped"),
    ("SO-10435", "2026-12-19", "Tidewater Freight Services", "OFC-5001", "$319.92", "SHIPPED"),
    EMPTY_CELLS,
    ("SO-10436", "12/20/2026", "Cedar & Pine Architects", "FUR-1001", "$658.00", "shipped"),
    ("SO-10437", "20-Dec-2026", "Summit Ridge Credit Union", "BRK-3001", "$246.00", "SHIPPED"),
    # Refund keyed as a negative order
    ("SO-10438", "2026-12-20", "Lakeshore Veterinary Clinic", "OFC-5002", "-50.00", "PENDING"),
    # Exported while pending, then again after it shipped
    ("SO-10439", "12/20/2026", "Ironside Machine Works", "CLN-4001", "$192.00", "PENDING"),
    ("SO-10440", "2026-12-21", DISTRICT, "OFC-5001", "$1,199.70", "  shipped "),
    ("SO-10441", "12/21/2026", "Northgate Physical Therapy", "FUR-1001", "$658.00", "Shipped"),
    ("so-10439", "12/21/2026", "Ironside Machine Works", "CLN-4001", "$192.00", "shipped"),
    ("SO-10442", "21-Dec-2026", "Maple Street Books", "BRK-3001", " $123.00 ", "PENDING"),
    ("SO-10443", "2026-12-21", "Bluebonnet Learning Center", "CLN-4001", "$144.00", "refunded"),
    SPACES_ONLY,
    ("SO-10444", "12/22/2026", "Harborview Dental Group", "OFC-5002", "$298.00", "SHIPPED"),
    ("SO-10445", "22-Dec-2026", "Tidewater Freight Services", "BRK-3002", "$216.75", "Pending"),
    ("SO-10446", "2026-12-22", "Cedar & Pine Architects", "ELC-2002", "$399.95", "PENDING"),
    ("SO-10447", "12/23/2026", "Summit Ridge Credit Union", "ELC-2001", "$1,875.00", "pending"),
]

PREVIOUS_WEEK = [
    ("Order_ID", "Order_Date", "Customer", "SKU", "Amount", "Status"),
    ("SO-10394", "2026-12-10", "Harborview Dental Group", "FUR-1001", "$1,316.00", "SHIPPED"),
    ("SO-10395", "2026-12-10", "Maple Street Books", "BRK-3001", "$123.00", "SHIPPED"),
    ("SO-10396", "12/10/2026", "Ironside Machine Works", "CLN-4002", "$598.00", "Shipped"),
    ("SO-10397", "2026-12-10", "Cedar & Pine Architects", "ELC-2001", "$1,875.00", "SHIPPED"),
    ("SO-10398", "2026-12-11", "Northgate Physical Therapy", "OFC-5001", "$159.96", "SHIPPED"),
    ("SO-10399", "11-Dec-2026", "Summit Ridge Credit Union", "FUR-1002", "$2,247.00", " shipped"),
    ("SO-10400", "2026-12-11", "Lakeshore Veterinary Clinic", "CLN-4001", "$192.00", "SHIPPED"),
    ("SO-10401", "2026-12-11", "Tidewater Freight Services", "BRK-3002", "$144.50", "SHIPPED"),
    ("SO-10402", "12/12/2026", "Bluebonnet Learning Center", "FUR-1001", "$658.00", "SHIPPED"),
    ("SO-10403", "2026-12-12", DISTRICT, "OFC-5001", "$1,199.70", "SHIPPED"),
    ("SO-10404", "2026-12-12", "Harborview Dental Group", "BRK-3001", "$184.50", "Shipped"),
    ("SO-10405", "2026-12-13", "Maple Street Books", "ELC-2002", "$159.98", "SHIPPED"),
    ("SO-10406", "13-Dec-2026", "Ironside Machine Works", "OFC-5002", "$596.00", "SHIPPED"),
    ("SO-10407", "2026-12-13", "Cedar & Pine Architects", "CLN-4001", "$96.00", "CANCELLED"),
    ("SO-10408", "2026-12-14", "Summit Ridge Credit Union", "ELC-2001", "$1,250.00", "SHIPPED"),
    ("SO-10409", "12/14/2026", "Northgate Physical Therapy", "BRK-3001", "$61.50", "shipped "),
    ("SO-10410", "2026-12-14", "Tidewater Freight Services", "FUR-1001", "$987.00", "SHIPPED"),
    ("SO-10411", "2026-12-14", "Lakeshore Veterinary Clinic", "OFC-5002", "$149.00", "SHIPPED"),
    ("SO-10412", "2026-12-15", "Bluebonnet Learning Center", "BRK-3002", "$72.25", "SHIPPED"),
    ("SO-10413", "15-Dec-2026", DISTRICT, "CLN-4001", "$1,152.00", "SHIPPED"),
    ("SO-10414", "2026-12-15", "Harborview Dental Group", "ELC-2002", "$239.97", "REFUNDED"),
    ("SO-10415", "2026-12-15", "Ironside Machine Works", "OFC-5001", "$239.94", "SHIPPED"),
    ("SO-10416", "12/16/2026", "Maple Street Books", "OFC-5001", "79.98", "SHIPPED"),
    ("SO-10417", "2026-12-16", "Cedar & Pine Architects", "FUR-1002", "$1,498.00", "SHIPPED"),
    ("SO-10418", "2026-12-16", "Summit Ridge Credit Union", "BRK-3001", "$246.00", "SHIPPED"),
]

CATEGORIES = [
    ("SKU", "Product", "Category"),
    ("FUR-1001", "Ergonomic Mesh Task Chair", "Furniture"),
    ("FUR-1002", "Height-Adjustable Standing Desk, 60 x 30 in, Walnut", "Furniture"),
    ("ELC-2001", "27 in USB-C Monitor", "Electronics"),
    ("ELC-2002", "Wireless Keyboard and Mouse Set", "Electronics "),
    ("BRK-3001", "Medium Roast Coffee, 5 lb Case", "Breakroom"),
    ("BRK-3002", "Compostable Cups, Case of 1,000", "Breakroom"),
    ("cln-4001", "Disinfecting Wipes, Case of 12", "Cleaning Supplies"),
    ("CLN-4002", "Commercial Upright Vacuum", "Cleaning Supplies"),
    ("OFC-5001", "Copy Paper, 10-Ream Case", " Office Supplies"),
    ("OFC-5002", "High-Yield Toner Cartridge", "Office Supplies"),
]

FILES = {
    "orders_current_week.csv": CURRENT_WEEK,
    "orders_prev_week.csv": PREVIOUS_WEEK,
    "categories_lookup.csv": CATEGORIES,
}


def write_samples(target_dir: Path) -> None:
    target_dir.mkdir(parents=True, exist_ok=True)
    for filename, rows in FILES.items():
        with (target_dir / filename).open("w", encoding="utf-8", newline="") as handle:
            csv.writer(handle, lineterminator="\n").writerows(rows)


if __name__ == "__main__":
    write_samples(SAMPLES_DIR)
    for filename, rows in FILES.items():
        print(f"samples/{filename}: {len(rows) - 1} rows")
