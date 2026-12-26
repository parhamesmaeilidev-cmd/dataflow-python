import unittest
import tempfile
from pathlib import Path
from openpyxl import load_workbook
from engine import compare, read, valid_ean
from report import export


class Tests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.file = Path(folder.name) / "list.csv"
        self.header = "SKU,Name,Price,Stock\n"

    def parse(self, body):
        self.file.write_text(self.header + body, encoding="utf8")
        return read(self.file, "Current")

    def test_sample(self):
        a, b = compare("previous.csv", "current.xlsx")
        self.assertEqual((len(a), len(b)), (11, 3))
        self.assertEqual(a[8][2], "Removed")
        self.assertEqual(a[9][2], "Added")

    def test_checksum(self):
        self.assertTrue(valid_ean("4006381333931"))
        self.assertFalse(valid_ean("4006381333932"))

    def test_ids(self):
        self.assertIn("001", self.parse("001,x,3,1")[0])

    def test_default_pack(self):
        self.assertEqual(self.parse("A,x,0,0")[0]["A"][3], 1)

    def test_invalid(self):
        for body in ["A,x,-1,3", "A,x,5,0.5", ",x,2,1", "A,,1,2", "A,x,NaN,1"]:
            with self.assertRaises(ValueError):
                self.parse(body)

    def test_headers(self):
        self.header = "sku,name,price,price\n"
        with self.assertRaises(ValueError):
            self.parse("A,x,1,1")

    def test_duplicate_exclusion(self):
        self.parse("DF-101,x,1,0\nDF-101,x,1,1\nB,y,1,3")
        r, q = compare("previous.csv", self.file)
        self.assertNotIn("DF-101", [x[0] for x in r])
        self.assertEqual(len(q), 2)

    def test_literal_text(self):
        self.parse("001,=1+1,2,3")
        p = self.file.with_suffix(".xlsx")
        export(p, compare("previous.csv", self.file))
        w = load_workbook(p)
        self.assertEqual(w["Inventory"]["B2"].data_type, "s")
        self.assertEqual(len(w.active._charts), 1)
        w.close()

    def test_pack(self):
        self.header = "SKU,Name,Price,Stock,Pack\n"
        with self.assertRaises(ValueError):
            self.parse("A,x,1,2,0")
