import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import Workbook
from location_pool import read_config


class ConfigTests(unittest.TestCase):
    def test_reload_and_validation(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "test.xlsx"
            book = Workbook()
            sheet = book.create_sheet("CONFIG")
            sheet.append(["Setting", "Value"])
            for key in ("PHENOMENON_VALUE", "FAILURE_CODE", "DUTY_CODE",
                        "REASON_CODE", "HANDLING", "DUTY_DEPARTMENT"):
                sheet.append([key, "sample"])
            for code in ("F142", "F173"):
                sheet["B3"] = code
                book.save(path)
                self.assertEqual(read_config(path)["FAILURE_CODE"], code)
            sheet["B3"] = None
            book.save(path)
            with self.assertRaisesRegex(ValueError, "FAILURE_CODE"):
                read_config(path)
