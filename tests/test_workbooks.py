"""Check the shipped Excel files without changing them or launching Excel."""
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

OUTPUT = Path(__file__).resolve().parents[1] / "output"
CENT = Decimal("0.01")


def sheet(archive, number):
    """Read these workbooks' inline labels, numbers, formulas and saved results."""
    xml = ET.fromstring(archive.read(f"xl/worksheets/sheet{number}.xml"))
    values, formulas = {}, {}
    for cell in xml.findall(".//{*}c"):
        key, kind = cell.get("r"), cell.get("t")
        if kind == "e":
            raise ValueError(f"Excel error on sheet {number} in {key}")
        formula = cell.findtext("{*}f")
        if formula:
            formulas[key] = formula
        raw = cell.findtext("{*}v")
        if kind == "inlineStr":
            values[key] = cell.findtext("{*}is/{*}t")
        elif raw:
            values[key] = raw if kind == "str" else Decimal(raw)
    return values, formulas


def ledger(cells):
    rows = defaultdict(Decimal)
    for i in range(2, len(cells) // 4 + 1):
        key = cells[f"A{i}"], int(cells[f"B{i}"]), cells[f"C{i}"]
        rows[key] += cells[f"D{i}"].quantize(CENT)
    return rows


class Workbooks(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with ZipFile(OUTPUT / "monthly_pivot.xlsx") as book:
            cls.summary, cls.detail, actual, plan, cls.accounts, cls.pivot = [
                sheet(book, i)[0] for i in range(1, 7)]
            cls.actual, cls.plan = ledger(actual), ledger(plan)
            cls.codes = {cls.accounts[f"A{i}"] for i in range(2, 9)}

    def test_base_and_pivot_have_matching_formulas_and_inputs(self):
        with ZipFile(OUTPUT / "budget_vs_actual.xlsx") as base, \
                ZipFile(OUTPUT / "monthly_pivot.xlsx") as pivot:
            for number in range(1, 6):
                values, formulas = sheet(base, number)
                other, other_formulas = sheet(pivot, number)
                self.assertEqual(formulas, other_formulas)
                self.assertEqual(values, {k: v for k, v in other.items() if k not in formulas})
            for i, name in enumerate(["tblActual", "tblBudget", "tblAccount"], 1):
                table = ET.fromstring(base.read(f"xl/tables/table{i}.xml"))
                self.assertEqual(table.get("displayName"), name)

    def test_xlookup_references_and_results(self):
        self.assertEqual(len(self.codes), 7)
        with ZipFile(OUTPUT / "monthly_pivot.xlsx") as book:
            _, formulas = sheet(book, 2)
        for row in range(4, 11):
            code = self.detail[f"A{row}"]
            match, = [i for i in range(2, 9) if self.accounts[f"A{i}"] == code]
            for col in "BC":
                address = f"{col}{row}"
                expected = f"_xlfn.XLOOKUP($A{row},Accounts!$A$2:$A$8,Accounts!${col}$2:${col}$8)"
                self.assertEqual(formulas[address], expected)
                self.assertEqual(self.detail[address], self.accounts[f"{col}{match}"])

    def test_branch_profits_and_total(self):
        self.assertEqual(self.actual.keys(), self.plan.keys())
        self.assertEqual(len(self.plan), 168)
        for i in range(6, 11):
            branch = self.summary[f"A{i}"]
            sales, costs = [], []
            for source in (self.plan, self.actual):
                amounts = [(code, value) for (b, _, code), value in source.items()
                           if i == 10 or b == branch]
                sales.append(sum(v for code, v in amounts if code.startswith("4")))
                costs.append(sum(v for code, v in amounts if code.startswith("5")))
            budget, actual = [x - y for x, y in zip(sales, costs)]
            variance = actual - budget
            for col, value in zip("BCDEFGH", sales + costs + [budget, actual, variance]):
                self.assertEqual(self.summary[f"{col}{i}"].quantize(CENT), value)
            ratio = variance / abs(budget)
            self.assertAlmostEqual(self.summary[f"I{i}"], ratio, places=8)
            if i < 10:
                status = "Act" if ratio <= Decimal("-0.10") else "Watch" if ratio < 0 else "On plan"
                self.assertEqual(self.summary[f"J{i}"], status)
        self.assertEqual(variance, Decimal("-34756.85"))

    def test_pivot_detail_and_subtotals(self):
        seen = set()
        for row in range(6, 41):
            label = self.pivot[f"A{row}"]
            if label in self.codes:
                account = label
            for col in "BCDEFG":
                month = int(self.pivot[f"{col}5"])
                if label in self.codes:
                    expected = sum(v for (_, m, c), v in self.actual.items()
                                   if m == month and c == label)
                else:
                    key = label, month, account
                    self.assertIn(key, self.actual)
                    seen.add(key)
                    expected = self.actual[key]
                self.assertEqual(self.pivot[f"{col}{row}"].quantize(CENT), expected)
        self.assertEqual(seen, set(self.actual))

    def test_second_quarter_ingredient_impact(self):
        keys = [key for key in self.plan if key[1] >= 4 and key[2] == "5000"]
        self.assertEqual(sum(self.plan[k] - self.actual[k] for k in keys), Decimal("-11555.07"))
        selected = [k for k in keys if k[0] == "Ganjlik"]
        self.assertEqual(sum(self.actual[k] for k in selected), Decimal("38651.05"))


if __name__ == "__main__":
    unittest.main()
