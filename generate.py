"""Create a reproducible, entirely fictional sales export."""
from datetime import date, timedelta
from pathlib import Path
from random import Random

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

HEADERS = ("Order ID", "Order date", "Customer", "Region", "Quantity", "Unit price")
CUSTOMERS = ("Nimbus Finch", "Cobalt Acorn", "Paper Comet", "Orchid Lantern",
             "Imaginary Kestrel", "Tangerine Moon", "Lunar Thimble", "Velvet Pixel")
REGIONS = ("North", "South", "East", "West")


def generate(path=Path("messy_sales.xlsx")):
    rng = Random(2026)
    rows = []
    for i in range(1, 571):
        day = date(2026, 1, 1) + timedelta(days=rng.randrange(365))
        # Make both slash conventions identifiable except for deliberate test cases.
        if i % 4 in (2, 3) and day.day <= 12:
            day = day.replace(day=day.day + 12)
        when = (day, day.isoformat(), day.strftime("%d/%m/%Y"), day.strftime("%m/%d/%Y"))[i % 4]
        customer = rng.choice(CUSTOMERS)
        region = rng.choice(REGIONS)
        quantity = rng.randint(1, 18)
        price = rng.randint(250, 24999) / 100
        if i % 3 == 0:
            customer = "  " + customer.upper().replace(" ", "   ") + " "
        if i % 5 == 0:
            region = " " + region[0].lower() + " "
        elif i % 7 == 0:
            region = region.upper()
        if i % 6 == 0:
            quantity = str(quantity)
        if i % 3:
            price = f"{price:.2f}".replace(".", "," if i % 3 == 1 else ".")
        if i % 29 == 0:
            when = "03/04/2026"
        if i % 37 == 0:
            quantity = -int(quantity)
        if i % 43 == 0:
            customer = None
        if i % 53 == 0:
            price = None
        rows.append([f"DEMO-{i:04d}", when, customer, region, quantity, price])

    rows.extend([row.copy() for row in rows[:28] + rows[29:31]])
    book = Workbook()
    book.properties.title = "Fictional sales • training data only"
    sheet = book.active
    sheet.title = "Fictional sales"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(row)
    for col, width in zip("ABCDEF", (17, 18, 32, 15, 14, 15)):
        sheet.column_dimensions[col].width = width
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="485667")
    sheet.freeze_panes = "A2"
    with Path(path).open("xb") as stream:
        book.save(stream)
    print(f"Created {path} with {len(rows)} fictional sales rows.")


if __name__ == "__main__":
    generate()
