"""Validate a fictional sales export and write a separate, auditable Excel report."""
import argparse
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
import re

from openpyxl import Workbook, load_workbook

from generate import HEADERS, REGIONS, CUSTOMERS
from report import build_report


def parse_date(value):
    if isinstance(value, datetime):
        if value.time() != datetime.min.time():
            raise ValueError("Time of day is not supported")
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    if re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", text):
        return date.fromisoformat(text)
    if not re.fullmatch(r"[0-9]{1,2}/[0-9]{1,2}/[0-9]{4}", text):
        raise ValueError("Expected an Excel date, YYYY-MM-DD or a slash date")
    candidates = set()
    for pattern in ("%d/%m/%Y", "%m/%d/%Y"):
        try:
            candidates.add(datetime.strptime(text, pattern).date())
        except ValueError:
            continue
    if len(candidates) > 1:
        raise ValueError("Ambiguous date: both day/month and month/day are valid")
    if not candidates:
        raise ValueError("Invalid calendar date")
    return candidates.pop()


def parse_decimal(value):
    text = str(value).strip()
    if not re.fullmatch(r"[+-]?[0-9]+(?:[.,][0-9]{1,2})?", text):
        raise ValueError("Expected a number with at most two decimals and no grouping")
    number = Decimal(text.replace(",", "."))
    if abs(number) >= 10**10:
        raise ValueError("Number outside demo range")
    return number


def quantity(value):
    number = parse_decimal(value)
    if number <= 0 or number != int(number):
        raise ValueError("Quantity must be a positive whole number")
    return int(number)


def price(value):
    number = parse_decimal(value)
    if number <= 0:
        raise ValueError("Unit price must be positive")
    return number


def canonical(value, choices):
    key = " ".join(str(value).split()).casefold()
    for name in choices:
        if key == name.casefold() or (choices == REGIONS and key == name[0].lower()):
            return name
    raise ValueError("Unrecognized name in the fictional sales directory")


def order_id(value):
    if not isinstance(value, str):
        raise ValueError("Order ID must be text")
    return value.strip().upper()


def sales_date(value):
    day = parse_date(value)
    if day.year != 2026:
        raise ValueError("Outside the 2026 reporting year")
    return day


RULES = (
    (order_id, "Trimmed or uppercased order ID"),
    (sales_date, "Converted text to an Excel date"),
    (lambda v: canonical(v, CUSTOMERS), "Standardized customer name and spacing"),
    (lambda v: canonical(v, REGIONS), "Expanded or standardized region"),
    (quantity, "Converted text to an integer"),
    (price, "Converted text to a numeric price"),
)


@dataclass
class Counts:
    total: int = 0
    clean: int = 0
    duplicates: int = 0
    rejected: int = 0

    def __str__(self):
        return (f"Input rows: {self.total} = clean: {self.clean} + "
                f"duplicates: {self.duplicates} + rejected: {self.rejected}")


def validate(sheet):
    rows = sheet.iter_rows()
    if tuple(c.value for c in next(rows, [])) != HEADERS:
        raise ValueError(f"Expected columns: {HEADERS}")
    accepted, issues, seen = [], [], {}
    counts = Counts()
    for row_number, cells in enumerate(rows, 2):
        counts.total += 1
        values, changes, errors = [], [], []
        for field, cell, (convert, reason) in zip(HEADERS, cells, RULES, strict=True):
            old = cell.value
            try:
                if old is None or not str(old).strip():
                    raise ValueError("Required value is blank")
                if cell.data_type in ("f", "e"):
                    raise ValueError("Source formula or Excel error is not a sales value")
                new = convert(old)
            except ValueError as exc:
                errors.append((field, old, None, str(exc)))
                continue
            values.append(new)
            if isinstance(old, str) and old != new:
                changes.append((field, old, new, reason))

        if errors:
            counts.rejected += 1
            issues.extend((row_number, "Rejected", *error) for error in errors)
            continue

        key = values[0]
        if key in seen:
            first, previous = seen[key]
            duplicate = values == previous
            if duplicate:
                counts.duplicates += 1
            else:
                counts.rejected += 1
            status = "Duplicate" if duplicate else "Rejected"
            reason = "Same order as" if duplicate else "Order ID conflicts with"
            issues.append((row_number, status, HEADERS[0], cells[0].value, None,
                           f"{reason} source row {first}"))
            continue

        seen[key] = row_number, values
        counts.clean += 1
        accepted.append([*values, row_number])
        issues.extend((row_number, "Changed", *change) for change in changes)

    if counts.total != counts.clean + counts.duplicates + counts.rejected:
        raise RuntimeError("Row counts do not reconcile")
    return accepted, issues, counts


def clean(source, destination):
    source, destination = Path(source), Path(destination)
    if source.resolve() == destination.resolve():
        raise ValueError("Input and output must be different files")
    with source.open("rb") as stream:
        original = load_workbook(stream, read_only=True, data_only=False, keep_links=False)
        try:
            accepted, issues, counts = validate(original.active)
        finally:
            original.close()
    result = Workbook()
    build_report(result, accepted, issues, counts)
    with destination.open("xb") as stream:
        result.save(stream)
    print(counts)
    return counts


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", nargs="?", default="messy_sales.xlsx")
    parser.add_argument("destination", nargs="?", default="clean_sales.xlsx")
    args = parser.parse_args()
    try:
        clean(args.source, args.destination)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
