import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
import ndb_open_billing_counts as ndb


class TestCounts(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "example.xlsx"

    def read(self, first="-", total=50, prefs=None, header="総計"):
        book = Workbook()
        for sheet, value in [(book.active, first), (book.create_sheet(), 0)]:
            sheet.append(["診療年月：2024年04月～2025年03月"])
            sheet.append(["診療行為\nコード", header])
            sheet.append([None, None, *(prefs or ndb.PREFECTURES)])
            sheet.append(["123456789", total if sheet == book.active else 46, value, *([1]*46)])
        book.save(self.path)
        return ndb.read_counts(self.path, fiscal_year=2024, codes="123456789")

    def test_components(self):
        rows = self.read()
        self.assertEqual(len(rows), 94)
        self.assertNotIn("residual", rows[0])
        self.assertEqual(rows[47]["status"], "zero")
        self.assertEqual(ndb.combine_counts(rows[::47]), dict(
            count=None, published_subtotal=0, n_suppressed=1, n_missing=0))
        for group in [rows[:2], [rows[0], rows[0]]]:
            with self.assertRaises(ValueError):
                ndb.combine_counts(group)

    def test_labels(self):
        book = Workbook()
        sheet = book.active
        sheet.append(["分類コード", "診療行為コード", "診療行為", "総計"])
        sheet.append([None]*4 + ndb.PREFECTURES)
        sheet.append(["C001", "123456789", "first", 47] + [1]*47)
        sheet.append([None, "123456780", "second", 47] + [1]*47)
        book.save(self.path)
        with self.assertRaisesRegex(ValueError, "Specify fiscal_year"):
            ndb.read_counts(self.path, codes="123456780")
        row = ndb.read_counts(self.path, fiscal_year=2024, codes="123456780")[0]
        self.assertEqual(row["procedure_name"], "second")
        self.assertEqual(row["classification_code"], "C001")
        self.assertTrue(row["classification_inherited"])

    def test_new_addon_group(self):
        book = Workbook()
        sheet = book.active
        sheet.append(["加算", " ", " ", "診療行為コード", "診療行為", "総計"])
        sheet.append([None]*6 + ndb.PREFECTURES)
        for group, label, code in [("A", "C171-2", "123456789"),
                                   ("通則加算・注加算", None, "114000370"),
                                   (None, None, "123456780")]:
            sheet.append([group, label, None, code, "procedure", 47] + [1]*47)
        book.save(self.path)
        rows = ndb.read_counts(self.path, fiscal_year=2017, codes=["114000370", "123456780"])
        self.assertEqual(len(rows), 94)
        for row in rows:
            self.assertIsNone(row["classification_code"])
            self.assertFalse(row["classification_inherited"])

    def test_missing(self):
        rows = self.read(None)
        self.assertEqual(rows[0]["status"], "missing")
        self.assertEqual(ndb.combine_counts(rows[::47])["n_missing"], 1)

    def test_suppression_can_include_zero(self):
        rows = self.read(first="-", total=46)
        self.assertIsNone(rows[0]["count"])
        self.assertEqual(rows[0]["status"], "suppressed")
        self.assertEqual(rows[0]["national_total"], 46)

    def test_validation(self):
        for args in [dict(first="?"), dict(first=1), dict(total=45),
                     dict(prefs=ndb.PREFECTURES[::-1]), dict(header="総計（患者数）")]:
            with self.subTest(args=args), self.assertRaises(ValueError):
                self.read(**args)

    def test_fiscal_year(self):
        for heading, expected in [("H26年04月～H27年03月", 2014),
                                  ("H31年04月～R02年03月", 2019),
                                  ("2023年04月～2024年03月", 2023)]:
            rows = iter([["診療年月：" + heading], ["診療行為コード", "総計"],
                         [None, None, *ndb.PREFECTURES]])
            self.assertEqual(ndb._layout(rows, None)[-1], expected)

    def test_selection(self):
        self.read()
        def select(year=2024, codes="123456789", sheets=None):
            return ndb.read_counts(self.path, fiscal_year=year, codes=codes, sheets=sheets)

        self.assertEqual(len(select(sheets="Sheet")), 47)
        for args in [dict(year=2023), dict(codes=123456789), dict(codes=["123456789", "111111111"]),
                     dict(sheets="absent"), dict(sheets=["Sheet", "Sheet"])]:
            with self.subTest(args=args), self.assertRaises(ValueError):
                select(**args)

    def test_total_and_missing(self):
        rows = self.read(first=4)
        self.assertEqual(ndb.combine_counts(rows[::47])["count"], 4)
        rows = self.read(first=None, total=None)
        self.assertEqual(rows[0]["national_status"], "missing")
        self.assertIsNone(ndb.combine_counts(rows[::47])["count"])

    def test_export(self):
        rows = self.read()
        path = self.path.with_suffix(".csv")
        ndb.write_csv(rows, path)
        with path.open(encoding="utf-8-sig") as f:
            saved = list(csv.DictReader(f))
        self.assertEqual(saved[0]["prefecture_code"], "01")
        self.assertEqual(saved[0]["count"], "")
        self.assertEqual(saved[47]["count"], "0")
