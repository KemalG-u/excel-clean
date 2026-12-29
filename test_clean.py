import contextlib
from collections import Counter
from datetime import date, datetime
from decimal import Decimal
import io
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from openpyxl import Workbook, load_workbook

from clean import Counts, clean, parse_date, parse_decimal
from generate import HEADERS, REGIONS, generate


class ParsingTests(unittest.TestCase):
    def test_ambiguous_dates(self):
        with self.assertRaisesRegex(ValueError, "Ambiguous"):
            parse_date("03/04/2026")
        for text in ("13/04/2026", "04/13/2026", "2026-04-13"):
            self.assertEqual(parse_date(text), date(2026, 4, 13))
        self.assertEqual(parse_date("04/04/2026"), date(2026, 4, 4))
        with self.assertRaises(ValueError):
            parse_date("31/02/2026")

    def test_decimal_parsing(self):
        for value in (" 12,50 ", "12.50", 12.5):
            self.assertEqual(parse_decimal(value), Decimal("12.50"))
        for bad in ("1,234", "1.234,56", "1,234.56", "NaN", "", True):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                parse_decimal(bad)


class WorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = TemporaryDirectory(dir=Path.cwd())
        cls.addClassCleanup(tmp.cleanup)
        cls.root = Path(tmp.name)
        cls.source = cls.root / "input.xlsx"
        cls.output = cls.root / "output.xlsx"
        console = io.StringIO()
        with contextlib.redirect_stdout(console):
            generate(cls.source)
            cls.before = cls.source.read_bytes()
            cls.counts = clean(cls.source, cls.output)
        cls.last_line = console.getvalue().splitlines()[-1]
        cls.book = load_workbook(cls.output)
        cls.original = load_workbook(cls.source)
        cls.addClassCleanup(cls.book.close)
        cls.addClassCleanup(cls.original.close)

    def test_reconciliation(self):
        self.assertEqual(self.counts, Counts(600, 513, 30, 57))
        self.assertEqual(self.last_line, str(self.counts))
        accepted = {c.value for c in self.book["Clean"]["H"][1:]}
        issues = list(self.book["Issues"].values)[1:]
        duplicates = {row for row, status, *_ in issues if status == "Duplicate"}
        rejected = {row for row, status, *_ in issues if status == "Rejected"}
        self.assertEqual((len(accepted), len(duplicates), len(rejected)), (513, 30, 57))
        source_rows = set(range(2, self.original.active.max_row + 1))
        self.assertEqual(accepted | duplicates | rejected, source_rows)
        self.assertEqual(len(accepted) + len(duplicates) + len(rejected), len(source_rows))

    def test_input_unchanged_and_overwrite_refused(self):
        self.assertEqual(self.source.read_bytes(), self.before)
        with self.assertRaises(ValueError):
            clean(self.source, self.source)
        with self.assertRaises(FileExistsError):
            generate(self.source)
        with self.assertRaises(FileExistsError):
            clean(self.source, self.output)
        self.assertEqual(self.source.read_bytes(), self.before)

    def test_typed_sales_and_audit_coverage(self):
        sheet = self.book["Clean"]
        self.assertEqual(sheet.freeze_panes, "A2")
        self.assertEqual(sheet.tables["Sales"].ref, f"A1:H{sheet.max_row}")
        changes = {}
        for row, status, field, old, new, reason in list(self.book["Issues"].values)[1:]:
            self.assertTrue(reason)
            if status == "Changed":
                changes[row, field] = (old, new)
            else:
                self.assertEqual(new, "(excluded)")
        expected = {}
        for record in list(sheet.values)[1:]:
            source = record[-1]
            self.assertIsInstance(record[1], datetime)
            self.assertIsInstance(record[4], int)
            self.assertIsInstance(record[5], (int, float))
            self.assertIn(record[3], REGIONS)
            self.assertGreater(record[4], 0)
            for col, field in enumerate(HEADERS, 1):
                old = self.original.active.cell(source, col).value
                new = record[col - 1]
                if old != new:
                    expected[source, field] = (old, new)
        self.assertEqual(changes, expected)

    def test_readme_check_figures(self):
        amounts = Counter()
        for _, day, _, region, qty, price, *_ in list(self.book["Clean"].values)[1:]:
            amounts[day.month, region] += qty * Decimal(str(price))
        self.assertEqual(len(amounts), 48)
        self.assertEqual(amounts[1, "North"], Decimal("19025.94"))
        self.assertEqual(sum(amounts[1, r] for r in REGIONS), Decimal("53395.37"))
        self.assertEqual(sum(amounts.values()), Decimal("623078.48"))

    def test_formulas_and_native_chart(self):
        self.assertEqual(self.book.sheetnames, ["Clean", "Summary", "Issues"])
        sheet = self.book["Summary"]
        self.assertEqual(len(sheet._charts), 1)
        series = sheet._charts[0].series[0]
        self.assertEqual(series.val.numRef.f, "'Summary'!$F$6:$F$17")
        self.assertEqual(series.cat.numRef.f, "'Summary'!$A$6:$A$17")
        for row in range(6, 18):
            self.assertEqual(sheet[f"A{row}"].value, datetime(2026, row - 5, 1))
            for col, region in zip("BCDE", REGIONS):
                self.assertEqual(sheet[f"{col}5"].value, region)
                cell = sheet[f"{col}{row}"]
                self.assertEqual(cell.data_type, "f")
                self.assertIn(f"SUMIFS(Sales[Revenue],Sales[Region],{col}$5", cell.value)
                self.assertIn(f'Sales[Order date],">="&$A{row}', cell.value)
                self.assertIn(f'Sales[Order date],"<"&DATE(YEAR($A{row}),MONTH($A{row})+1,1)', cell.value)
            self.assertEqual(sheet[f"F{row}"].value, f"=SUM(B{row}:E{row})")
        for col in "BCDEF":
            self.assertEqual(sheet[f"{col}18"].value, f"=SUM({col}6:{col}17)")
        for cell in self.book["Clean"]["G"][1:]:
            self.assertEqual(cell.value, f"=ROUND(E{cell.row}*F{cell.row},2)")

    def test_duplicates_conflicts_and_ambiguous_rows(self):
        source = self.root / "edge.xlsx"
        output = self.root / "edge_report.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.append(HEADERS)
        for when, price in [("03/04/2026", 12), ("2026-04-03", "12,00"),
                            (date(2026, 4, 3), 12), ("2026-04-03", 13), ("=TODAY()", 1)]:
            sheet.append(["A", when, "Paper Comet", "North", 2, price])
        book.save(source)
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(clean(source, output), Counts(5, 1, 1, 3))
        result = load_workbook(output)
        self.addCleanup(result.close)
        self.assertEqual(result["Clean"]["H2"].value, 3)
        issues = {r[0]: r for r in list(result["Issues"].values)[1:]}
        self.assertEqual(issues[2][3], "03/04/2026")
        self.assertIn("Ambiguous", issues[2][-1])
        self.assertEqual(issues[4][1], "Duplicate")
        self.assertIn("conflicts", issues[5][-1])
        self.assertEqual(issues[6][3], "=TODAY()")
        self.assertTrue(all(c.data_type != "f" for c in result["Issues"]["D"]))


if __name__ == "__main__":
    unittest.main()
