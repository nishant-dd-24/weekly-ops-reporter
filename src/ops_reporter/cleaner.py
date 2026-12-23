"""CSV ingestion: normalize, quarantine, deduplicate, and account for every row."""

import csv
import re
from dataclasses import dataclass
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pandas as pd

from ops_reporter.config import (
    CATEGORY_FILE,
    CURRENT_WEEK_FILE,
    PREVIOUS_WEEK_FILE,
    ReportError,
)

CURRENT = "current"
PREVIOUS = "previous"
UNCATEGORIZED = "Uncategorized"

STATUSES = ("SHIPPED", "PENDING", "CANCELLED", "REFUNDED")
STATUS_ALIASES = {"CANCELED": "CANCELLED"}

# Slash dates are month first. Anything outside this list is quarantined, not guessed.
DATE_FORMATS = ("%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y")

# Commas must sit on thousands, so a European "1.250,00" is rejected instead of misread.
AMOUNT_PATTERN = re.compile(
    r"(?P<lead>[-(])?\s*\$?\s*(?P<inner>-)?"
    r"(?P<number>(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?)\s*(?P<close>\))?"
)

ORDER_COLUMNS = ("order_id", "order_date", "customer", "sku", "amount", "status")
LOOKUP_COLUMNS = ("sku", "product", "category")
CLEAN_COLUMNS = [
    "period",
    "order_id",
    "order_date",
    "customer",
    "sku",
    "product",
    "category",
    "amount",
    "status",
]
QUARANTINE_COLUMNS = [*CLEAN_COLUMNS, "source_file", "source_line", "reason"]


@dataclass(frozen=True)
class CleaningAudit:
    raw_rows: int
    blank_rows_dropped: int
    duplicates_removed: int
    invalid_rows_quarantined: int
    clean_rows: int


@dataclass(frozen=True)
class CleaningResult:
    orders: pd.DataFrame
    quarantined: pd.DataFrame
    audit: CleaningAudit


def parse_date(text: str) -> date | None:
    for date_format in DATE_FORMATS:
        try:
            return datetime.strptime(text.strip(), date_format).date()
        except ValueError:
            continue
    return None


def parse_amount(text: str) -> Decimal | None:
    """Read "$1,250.00", "-50" or "(50.00)" to the cent. None if it is anything else."""
    match = AMOUNT_PATTERN.fullmatch(text.strip())
    if not match:
        return None
    in_parentheses = match["lead"] == "("
    if in_parentheses != bool(match["close"]) or (match["lead"] and match["inner"]):
        return None
    amount = Decimal(match["number"].replace(",", ""))
    if match["lead"] or match["inner"]:
        amount = -amount
    return amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def parse_status(text: str) -> str | None:
    status = text.strip().upper()
    status = STATUS_ALIASES.get(status, status)
    return status if status in STATUSES else None


def clean_orders(input_dir: Path) -> CleaningResult:
    """Clean both weekly exports. The file an order came from decides its period."""
    catalog = _load_catalog(input_dir / CATEGORY_FILE)
    records: list[dict] = []
    raw_rows = blank_rows = 0
    for period, filename in ((CURRENT, CURRENT_WEEK_FILE), (PREVIOUS, PREVIOUS_WEEK_FILE)):
        for line, row in _read_rows(input_dir / filename, ORDER_COLUMNS):
            raw_rows += 1
            if not any(row.values()):
                blank_rows += 1
                continue
            records.append(
                {
                    "period": period,
                    "source_file": filename,
                    "source_line": line,
                    **_normalize(row, catalog),
                }
            )

    rows = pd.DataFrame(records, columns=QUARANTINE_COLUMNS)
    kept = _deduplicate(rows)
    is_clean = kept["reason"] == ""
    orders = kept.loc[is_clean, CLEAN_COLUMNS].reset_index(drop=True)
    quarantined = kept.loc[~is_clean].reset_index(drop=True)
    audit = CleaningAudit(
        raw_rows=raw_rows,
        blank_rows_dropped=blank_rows,
        duplicates_removed=len(rows) - len(kept),
        invalid_rows_quarantined=len(quarantined),
        clean_rows=len(orders),
    )
    return CleaningResult(orders=orders, quarantined=quarantined, audit=audit)


def _normalize(row: dict[str, str], catalog: dict[str, tuple[str, str]]) -> dict:
    """Parse one row. Fields that cannot be read keep their original text for review."""
    order_date = parse_date(row["order_date"])
    amount = parse_amount(row["amount"])
    status = parse_status(row["status"])
    sku = row["sku"].upper()
    product, category = catalog.get(sku, ("", UNCATEGORIZED))

    reasons = []
    if not row["order_id"]:
        reasons.append("order ID is missing")
    if order_date is None:
        reasons.append(_unreadable("date", row["order_date"]))
    if amount is None:
        reasons.append(_unreadable("amount", row["amount"]))
    elif amount <= 0:
        reasons.append("amount is zero or negative")
    if status is None:
        reasons.append(_unreadable("status", row["status"]))

    return {
        "order_id": row["order_id"].upper(),
        "order_date": order_date.isoformat() if order_date else row["order_date"],
        "customer": row["customer"],
        "sku": sku,
        "product": product,
        "category": category,
        "amount": row["amount"] if amount is None else amount,
        "status": status or row["status"],
        "reason": "; ".join(reasons),
    }


def _unreadable(field: str, text: str) -> str:
    return f'{field} "{text}" is not recognized' if text else f"{field} is missing"


def _deduplicate(rows: pd.DataFrame) -> pd.DataFrame:
    """Keep one row per order ID and week: valid first, then latest date, then last in file.

    Rows without an ID cannot be matched to each other, so all of them go to review.
    """
    rank = pd.DataFrame(
        {
            "is_valid": rows["reason"] == "",
            "order_date": rows["order_date"].map(lambda text: parse_date(text) or date.min),
            "position": range(len(rows)),
        },
        index=rows.index,
    )
    ranked = rows.loc[rank.sort_values(["is_valid", "order_date", "position"]).index]
    is_superseded = ranked.duplicated(["period", "order_id"], keep="last") & (
        ranked["order_id"] != ""
    )
    return ranked[~is_superseded].sort_index()


def _load_catalog(path: Path) -> dict[str, tuple[str, str]]:
    """Map each SKU to its product and category. "furniture" and "Furniture" are one category."""
    catalog = {}
    spellings: dict[str, str] = {}
    for _, row in _read_rows(path, LOOKUP_COLUMNS):
        if row["sku"]:
            category = row["category"] or UNCATEGORIZED
            category = spellings.setdefault(category.casefold(), category)
            catalog[row["sku"].upper()] = (row["product"], category)
    return catalog


def _read_rows(path: Path, required: tuple[str, ...]) -> list[tuple[int, dict[str, str]]]:
    """Return (line number, trimmed row) for every data row, including blank ones."""
    try:
        with path.open(encoding="utf-8-sig", newline="") as handle:
            reader = csv.reader(handle)
            lines = [(reader.line_num, cells) for cells in reader]
    except FileNotFoundError:
        raise ReportError(
            f"{path} not found. The input folder needs {CURRENT_WEEK_FILE}, "
            f"{PREVIOUS_WEEK_FILE} and {CATEGORY_FILE}."
        ) from None
    except UnicodeDecodeError:
        raise ReportError(f"{path} is not UTF-8. Export it again as CSV UTF-8.") from None
    except (csv.Error, OSError) as error:
        raise ReportError(f"{path} could not be read: {error}") from error

    header = [_normalize_header(cell) for cell in lines[0][1]] if lines else []
    missing = [column for column in required if column not in header]
    if missing:
        found = ", ".join(column for column in header if column) or "none"
        raise ReportError(
            f"{path} is missing the column(s) {', '.join(missing)}. Columns found: {found}."
        )
    repeated = [column for column in required if header.count(column) > 1]
    if repeated:
        raise ReportError(f"{path} has more than one column named {', '.join(repeated)}.")

    rows = []
    for line, cells in lines[1:]:
        cells = [cell.strip() for cell in cells]
        if any(cells[len(header) :]):
            raise ReportError(
                f"{path} line {line} has more values than the header has columns. "
                'Put quotes around values that contain commas, such as "$1,250.00".'
            )
        cells += [""] * (len(header) - len(cells))
        row = dict(zip(header, cells))
        rows.append((line, {column: row[column] for column in required}))
    return rows


def _normalize_header(cell: str) -> str:
    return "_".join(cell.strip().lower().split())
